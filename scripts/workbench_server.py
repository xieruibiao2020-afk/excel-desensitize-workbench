#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
企业通用 · 纯本地表格双向脱敏与还原工作台服务 v3.0（零第三方依赖）
====================================================================
安全与架构约束：
1. 仅绑定本机回环地址 127.0.0.1（默认 18920 端口，被占用自动向上探测），绝不监听 0.0.0.0；
2. 纯 Python 3.9–3.13 标准库实现，零 pip install，不使用已移除的 cgi 模块；
3. 直接复用 scripts/excel_desensitize.py v2.0 双向引擎，不破坏原表样式、图片与公式；
4. 断网可用，所有文件与本地密码本绝不出本机。
"""

from __future__ import annotations

import argparse
import datetime
import io
import json
import mimetypes
import os
import platform
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request
import uuid
import webbrowser
import zipfile
import xml.etree.ElementTree as ET
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
    RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", str(BASE_DIR))).resolve()
    SCRIPTS_DIR = RESOURCE_DIR
else:
    BASE_DIR = Path(__file__).resolve().parent.parent
    RESOURCE_DIR = BASE_DIR
    SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import excel_desensitize as engine  # noqa: E402

APP_ID = "excel-desensitize-workbench"
APP_VERSION = "3.2"
BIND_HOST = "127.0.0.1"
DEFAULT_PORT = 18920
MAX_PORT_SCAN = 80
MAX_UPLOAD_BYTES = 120 * 1024 * 1024  # 120 MB
TEXT_RESTORE_EXTS = {".csv", ".md", ".txt"}
JOB_ID_RE = re.compile(r"^[a-zA-Z0-9_-]{8,64}$")

NS_MAIN = engine.NS_MAIN
NS_REL = engine.NS_REL

PRESET_ORDER = [
    ("finance", "财务部 · 对账/开票/回款/成本"),
    ("procurement-bom", "研发制造与采购部 · BOM/核价保图拆表"),
    ("sales-channel", "销售与渠道部 · 订单/线索/门店台账"),
    ("hr-admin", "人事与行政部 · 考勤/花名册/绩效薪酬"),
]

VAULT_CATEGORIES = [
    ("FP", "20位数电发票号"),
    ("TAX", "纳税人识别号/税号"),
    ("ID", "居民身份证号"),
    ("BANK", "银行账号"),
    ("TEL", "手机号码"),
    ("MAIL", "电子邮箱"),
    ("BZ", "普通备注"),
    ("HC", "红冲备注"),
]

SKIP_HEADERS = {
    "客户全称", "供应商全称", "原名称", "敏感名称", "原实体名称", "主体/银行全称", "经销商全称"
}


# ---------------------------------------------------------------------------
# 通用工具：文件名清洗、Multipart 解析（无 cgi 依赖）、安全备份、打开目录
# ---------------------------------------------------------------------------

def sanitize_filename(name: str, fallback: str = "upload.xlsx") -> str:
    cleaned = os.path.basename((name or "").replace("\\", "/")).strip()
    cleaned = re.sub(r"[\x00-\x1f<>:\"|?*]", "_", cleaned)
    if not cleaned or cleaned in (".", ".."):
        return fallback
    return cleaned


def _decode_disposition_param(header_val: str, param: str) -> Optional[str]:
    # 优先 RFC 5987 filename*=UTF-8''...
    m_ext = re.search(rf";\s*{param}\*\s*=\s*(?:UTF-8|utf-8)''([^;]+)", header_val)
    if m_ext:
        return urllib.parse.unquote(m_ext.group(1).strip().strip('"'))
    m_q = re.search(rf';\s*{param}\s*=\s*"((?:[^"\\]|\\.)*)"', header_val)
    if m_q:
        return m_q.group(1).replace('\\"', '"').replace("\\\\", "\\")
    m_raw = re.search(rf";\s*{param}\s*=\s*([^;\r\n]+)", header_val)
    if m_raw:
        return m_raw.group(1).strip()
    return None


def parse_multipart_form_data(content_type: str, body: bytes) -> Tuple[Dict[str, List[str]], List[Dict[str, Any]]]:
    """纯标准库 multipart/form-data 解析器（兼容 Python 3.9–3.13，不依赖 cgi）。"""
    m = re.search(r'boundary\s*=\s*(?:"([^"]+)"|([^;\s]+))', content_type, re.IGNORECASE)
    if not m:
        raise ValueError("请求缺少 multipart boundary 参数")
    boundary_str = m.group(1) or m.group(2)
    boundary = ("--" + boundary_str).encode("latin-1")

    fields: Dict[str, List[str]] = {}
    files: List[Dict[str, Any]] = []

    raw_parts = body.split(boundary)
    for part in raw_parts[1:]:
        if part.startswith(b"--"):
            break
        if part.startswith(b"\r\n"):
            part = part[2:]
        elif part.startswith(b"\n"):
            part = part[1:]
        if part.endswith(b"\r\n"):
            part = part[:-2]
        elif part.endswith(b"\n"):
            part = part[:-1]

        sep_idx = part.find(b"\r\n\r\n")
        sep_len = 4
        if sep_idx == -1:
            sep_idx = part.find(b"\n\n")
            sep_len = 2
        if sep_idx == -1:
            continue

        header_bytes = part[:sep_idx]
        payload = part[sep_idx + sep_len:]

        headers: Dict[str, str] = {}
        for line in header_bytes.decode("utf-8", errors="replace").splitlines():
            if ":" in line:
                k, v = line.split(":", 1)
                headers[k.strip().lower()] = v.strip()

        disp = headers.get("content-disposition", "")
        field_name = _decode_disposition_param(disp, "name")
        if not field_name:
            continue
        filename = _decode_disposition_param(disp, "filename")
        if filename is not None:
            files.append({
                "field": field_name,
                "filename": sanitize_filename(filename, fallback="未命名文件"),
                "content_type": headers.get("content-type", "application/octet-stream"),
                "data": payload,
            })
        else:
            fields.setdefault(field_name, []).append(payload.decode("utf-8", errors="replace"))

    return fields, files


def content_disposition_attachment(filename: str) -> str:
    safe_ascii = re.sub(r"[^A-Za-z0-9._-]", "_", filename) or "download.bin"
    quoted_utf8 = urllib.parse.quote(filename, safe="")
    return f"attachment; filename=\"{safe_ascii}\"; filename*=UTF-8''{quoted_utf8}"


def parse_bool_field(fields: Dict[str, List[str]], key: str, default: bool) -> bool:
    vals = fields.get(key)
    if not vals:
        return default
    v = vals[0].strip().lower()
    if v in ("1", "true", "yes", "on"):
        return True
    if v in ("0", "false", "no", "off"):
        return False
    return default


def open_local_folder(path: Path) -> Tuple[bool, str]:
    target = path.resolve()
    if not target.exists():
        return False, "目录不存在"
    sys_name = platform.system()
    try:
        if sys_name == "Darwin":
            subprocess.Popen(["open", str(target)])
            return True, "已在访达（Finder）中打开"
        if sys_name == "Windows":
            os.startfile(str(target))  # type: ignore[attr-defined]
            return True, "已在资源管理器（Explorer）中打开"
        subprocess.Popen(["xdg-open", str(target)])
        return True, "已在文件管理器中打开"
    except Exception as exc:
        return False, f"无法打开文件夹：{exc}"


def mask_vault_value(prefix: str, orig: str) -> str:
    s = orig or ""
    if prefix in ("BZ", "HC"):
        return f"[已遮罩 · {len(s)} 字]"
    if prefix == "MAIL" and "@" in s:
        user, dom = s.split("@", 1)
        head = user[:2] if len(user) >= 2 else user[:1]
        return f"{head}****@{dom}"
    if len(s) >= 8:
        return f"{s[:3]}{'*' * min(8, len(s) - 6)}{s[-3:]}"
    if len(s) >= 4:
        return f"{s[:1]}***{s[-1:]}"
    return "****"


# ---------------------------------------------------------------------------
# 报告结构化解析（与 excel_desensitize.py 输出严格对齐）
# ---------------------------------------------------------------------------

def build_synthetic_demo_xlsx() -> bytes:
    """在内存中构建一份 100% 合成假数据的财务营收毛利演示表（含乘积/汇总公式、百分比格式 %、发票号、手机号与备注），
    供新用户下载到本地后一键零污染体验「去程脱敏 + 金额缩放 → 回程 0 尾差还原」全闭环。
    """
    buf = io.BytesIO()
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '</Relationships>'
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="演示星辰科技有限公司台账" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )
    # xf 0: General, xf 1: 0.00 (currency), xf 2: 0.00% (numFmtId=10)
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '</cellXfs>'
        '</styleSheet>'
    )
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        '<dc:creator>王小明</dc:creator><cp:lastModifiedBy>王小明</cp:lastModifiedBy>'
        '</cp:coreProperties>'
    )

    def _istr(ref: str, val: str) -> str:
        esc = val.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        return f'<c r="{ref}" t="inlineStr"><is><t>{esc}</t></is></c>'

    headers = ["序号", "客户名称", "联系人手机", "数电发票号", "单价", "数量", "含税金额", "业务成本", "毛利率", "备注"]
    h_cells = "".join(_istr(f"{engine.idx_to_col(i)}1", h) for i, h in enumerate(headers, 1))
    r2 = (
        f'<row r="2">{_istr("A2", "1")}{_istr("B2", "演示星辰科技有限公司")}'
        f'<c r="C2"><v>13800138000.0</v></c>{_istr("D2", "24442000000123456789")}'
        f'<c r="E2" s="1"><v>2500</v></c><c r="F2"><v>4</v></c>'
        f'<c r="G2" s="1"><f>E2*F2</f><v>10000</v></c><c r="H2" s="1"><v>6000</v></c>'
        f'<c r="I2" s="2"><f>(G2-H2)/G2</f><v>0.4</v></c>'
        f'{_istr("J2", "演示星辰科技有限公司首期结算，联系人王小明")}</row>'
    )
    r3 = (
        f'<row r="3">{_istr("A3", "2")}{_istr("B3", "演示宏达供应链有限公司")}'
        f'<c r="C3"><v>13900139000</v></c>{_istr("D3", "24442000000987654321")}'
        f'<c r="E3" s="1"><v>1600</v></c><c r="F3"><v>5</v></c>'
        f'<c r="G3" s="1"><f>E3*F3</f><v>8000</v></c><c r="H3" s="1"><v>5200</v></c>'
        f'<c r="I3" s="2"><f>(G3-H3)/G3</f><v>0.35</v></c>'
        f'{_istr("J3", "演示宏达供应链有限公司季度对账单")}</row>'
    )
    r4 = (
        f'<row r="4">{_istr("A4", "合计")}{_istr("B4", "")}{_istr("C4", "")}{_istr("D4", "")}'
        f'{_istr("E4", "")}<c r="F4"><f>SUM(F2:F3)</f><v>9</v></c>'
        f'<c r="G4" s="1"><f>SUM(G2:G3)</f><v>18000</v></c>'
        f'<c r="H4" s="1"><f>SUM(H2:H3)</f><v>11200</v></c>'
        f'<c r="I4" s="2"><f>(G4-H4)/G4</f><v>0.3777777778</v></c>{_istr("J4", "")}</row>'
    )
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="A1:J4"/><sheetData><row r="1">{h_cells}</row>{r2}{r3}{r4}</sheetData>'
        '</worksheet>'
    )
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("docProps/core.xml", core_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buf.getvalue()


def parse_desensitize_report(report_text: str) -> Dict[str, Any]:
    replacements = 0
    replacement_items: List[Dict[str, Any]] = []
    auto_new = 0
    floating_expected = 0
    floating_actual = 0
    cell_images = 0
    image_ok = True
    kept_rows = 0
    scale_enabled = False
    scale_factor: Optional[str] = None
    scaled_cells = 0
    deep_cleaned = 0
    risk_warnings: List[str] = []
    in_risk_section = False

    for raw_line in report_text.splitlines():
        line = raw_line.strip()
        if not line:
            in_risk_section = False
            continue
        m_auto = re.search(r"顺延编号\s+(\d+)\s*条", line)
        if m_auto:
            auto_new = int(m_auto.group(1))
        m_scale = re.search(r"\[可逆金额缩放\].*?系数\s*×([0-9.]+).*?共缩放\s*(\d+)\s*处", line)
        if m_scale:
            scale_enabled = True
            scale_factor = m_scale.group(1)
            scaled_cells = int(m_scale.group(2))
        m_deep = re.search(r"\[深层死角清理\]\s*共处理\s*(\d+)\s*处", line)
        if m_deep:
            deep_cleaned = int(m_deep.group(1))
        m_rep = re.match(r"^-\s*已替换：(.+?)（共\s*(\d+)\s*处）$", line)
        if m_rep:
            cnt = int(m_rep.group(2))
            replacements += cnt
            replacement_items.append({"label": m_rep.group(1), "count": cnt})
        m_master = re.search(r"脱敏总表《.+?》：(\d+)\s*行\s*\|\s*浮动图\s*应留\s*(\d+)\s*/\s*实留\s*(\d+)\s*(\[通过\]|\[异常\])\s*\|\s*DISPIMG\s*(\d+)\s*处", line)
        if m_master:
            kept_rows = int(m_master.group(1))
            floating_expected = int(m_master.group(2))
            floating_actual = int(m_master.group(3))
            if m_master.group(4) != "[通过]":
                image_ok = False
            cell_images = int(m_master.group(5))
        if "[异常]" in line:
            image_ok = False
        if "高风险人工复核提醒" in line and line.startswith("⚠"):
            in_risk_section = True
            continue
        if in_risk_section and line.startswith("*"):
            risk_warnings.append(line.lstrip("* ").strip())

    has_any_img = (floating_expected > 0) or (cell_images > 0)
    if not image_ok:
        image_status = "warning"
    elif has_any_img:
        image_status = "passed"
    else:
        image_status = "none"

    return {
        "replacements": replacements,
        "replacement_items": replacement_items,
        "auto_new": auto_new,
        "kept_rows": kept_rows,
        "floating_expected": floating_expected,
        "floating_actual": floating_actual,
        "cell_images": cell_images,
        "image_ok": image_ok,
        "image_status": image_status,
        "scale_enabled": scale_enabled,
        "scale_factor": scale_factor,
        "scaled_cells": scaled_cells,
        "deep_cleaned": deep_cleaned,
        "risk_warnings": risk_warnings,
    }


def parse_restore_report(report_text: str) -> Dict[str, Any]:
    total_restored = 0
    unique_codes = 0
    exact_restored = 0
    fuzzy_restored = 0
    formula_synced = 0
    sheets_renamed = 0
    deep_restored = 0
    amount_restored_cells = 0
    amount_scale_factor: Optional[str] = None
    alias_notes: List[str] = []
    residual_suspects: List[Dict[str, Any]] = []
    legacy_mask_notes: List[str] = []
    restore_items: List[Dict[str, Any]] = []
    fuzzy_items: List[Dict[str, Any]] = []

    section = ""
    for raw_line in report_text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith("【一、"):
            section = "summary"
            continue
        if line.startswith("【二.5、") or line.startswith("【AI 改写代号容错还原明细】"):
            section = "fuzzy"
            continue
        if line.startswith("【二、"):
            section = "details"
            continue
        if line.startswith("【文本货币金额还原示例】"):
            section = "amount_samples"
            continue
        if line.startswith("【三、"):
            section = "aliases"
            continue
        if line.startswith("【四、"):
            section = "residual"
            continue

        m_tot = re.search(
            r"共还原替换：(\d+)\s*处（涉及\s*(\d+)\s*个不同代号(?:；其中精确匹配\s*(\d+)\s*处，AI\s*变形容错还原\s*(\d+)\s*处)?）",
            line,
        )
        if m_tot:
            total_restored = int(m_tot.group(1))
            unique_codes = int(m_tot.group(2))
            exact_restored = int(m_tot.group(3)) if m_tot.group(3) is not None else total_restored
            fuzzy_restored = int(m_tot.group(4)) if m_tot.group(4) is not None else 0
            continue
        m_f = re.search(r"公式内字符串同步还原：(\d+)\s*处", line)
        if m_f:
            formula_synced = int(m_f.group(1))
            continue
        m_sh = re.search(r"工作表标签名还原：(\d+)\s*个", line)
        if m_sh:
            sheets_renamed = int(m_sh.group(1))
            continue
        m_deep = re.search(r"深层节点同步还原：(\d+)\s*处", line)
        if m_deep:
            deep_restored = int(m_deep.group(1))
            continue
        m_amt = re.search(r"等比缩放金额还原：(\d+)\s*处（按系数\s*÷([0-9.]+)", line)
        if m_amt:
            amount_restored_cells = int(m_amt.group(1))
            amount_scale_factor = m_amt.group(2)
            continue

        if section in ("details", "") and line.startswith("- ") and "->" in line:
            m_it = re.match(r"^-\s*(.+?)\s*->\s*(.+?)（共\s*(\d+)\s*处）$", line)
            if m_it:
                restore_items.append({
                    "code": m_it.group(1),
                    "target": m_it.group(2),
                    "count": int(m_it.group(3)),
                })
        elif section == "fuzzy" and line.startswith("- ") and "->" in line:
            m_fz = re.match(r"^-\s*(.+?)\s*->\s*(.+?)（共\s*(\d+)\s*处）$", line)
            if m_fz:
                fuzzy_items.append({
                    "raw": m_fz.group(1),
                    "target": m_fz.group(2),
                    "count": int(m_fz.group(3)),
                })
        elif section == "aliases" and line.startswith("- 代号 "):
            alias_notes.append(line[2:].strip())
        elif line.startswith("* "):
            m_res = re.match(r"^\*\s*([^\s（(]+)[（(](?:残留\s*)?(\d+)\s*处[）)]$", line)
            if m_res:
                residual_suspects.append({"token": m_res.group(1), "count": int(m_res.group(2))})
        elif line.startswith("ℹ ") or line.startswith("说明：旧版"):
            legacy_mask_notes.append(line.lstrip("ℹ ").strip())

    return {
        "total_restored": total_restored,
        "unique_codes": unique_codes,
        "exact_restored": exact_restored,
        "fuzzy_restored": fuzzy_restored,
        "formula_synced": formula_synced,
        "sheets_renamed": sheets_renamed,
        "deep_restored": deep_restored,
        "amount_restored_cells": amount_restored_cells,
        "amount_scale_factor": amount_scale_factor,
        "alias_notes": alias_notes,
        "residual_suspects": residual_suspects,
        "legacy_mask_notes": legacy_mask_notes,
        "restore_items": restore_items,
        "fuzzy_items": fuzzy_items,
    }


# ---------------------------------------------------------------------------
# 本地映射表（脱敏映射表.xlsx）读写与冲突校验管理器（纯标准库）
# ---------------------------------------------------------------------------

class MappingManager:
    def __init__(self, base_dir: Path, lock: threading.Lock):
        self.base_dir = base_dir
        self.lock = lock
        self.map_path = base_dir / "脱敏映射表.xlsx"
        self.tpl_path = (base_dir / "脱敏映射表_模板.xlsx") if (base_dir / "脱敏映射表_模板.xlsx").exists() else (RESOURCE_DIR / "脱敏映射表_模板.xlsx")
        self.backup_dir = base_dir / "_workbench_backups"

    def ensure_map_file(self) -> Path:
        if not self.map_path.exists():
            if self.tpl_path.exists():
                shutil.copy2(str(self.tpl_path), str(self.map_path))
            else:
                engine.make_mapping_template(self.map_path)
        return self.map_path

    def _backup_map_file(self) -> Optional[Path]:
        if not self.map_path.exists():
            return None
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:18]
        dst = self.backup_dir / f"脱敏映射表_{ts}.xlsx.bak"
        shutil.copy2(str(self.map_path), str(dst))
        # 仅保留最近 30 份自动备份
        baks = sorted(self.backup_dir.glob("脱敏映射表_*.xlsx.bak"))
        for old in baks[:-30]:
            try:
                old.unlink()
            except OSError:
                pass
        return dst

    def _resolve_sheets(self, z: zipfile.ZipFile) -> List[Tuple[int, str, str]]:
        """返回 [(1-based index, sheet_name, zip_member_path), ...]"""
        sheets: List[Tuple[int, str, str]] = []
        if "xl/workbook.xml" in z.namelist() and "xl/_rels/workbook.xml.rels" in z.namelist():
            wb = ET.fromstring(z.read("xl/workbook.xml"))
            rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            rid_to_target: Dict[str, str] = {}
            for rel in rels:
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    t = target.lstrip("/")
                    if not t.startswith("xl/"):
                        t = "xl/" + t
                    rid_to_target[rid] = t
            for idx, sh in enumerate(wb.findall(f".//{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet"), start=1):
                name = sh.attrib.get("name", f"Sheet{idx}")
                rid = sh.attrib.get(f"{{{NS_REL}}}id", "")
                member = rid_to_target.get(rid, f"xl/worksheets/sheet{idx}.xml")
                if member in z.namelist():
                    sheets.append((idx, name, member))
        if not sheets:
            for idx, n in enumerate(sorted(x for x in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", x)), start=1):
                sheets.append((idx, f"工作表{idx}", n))
        return sheets

    def list_mappings(self, query: str = "", sheet_filter: Optional[int] = None) -> Dict[str, Any]:
        with self.lock:
            target = self.map_path if self.map_path.exists() else (self.tpl_path if self.tpl_path.exists() else None)
            exists = self.map_path.exists()
            if target is None:
                return {
                    "exists": False,
                    "path": str(self.map_path),
                    "sheets": [
                        {"index": 1, "name": "客户与经销商映射"},
                        {"index": 2, "name": "供应商与外协映射"},
                        {"index": 3, "name": "银行账户与主体映射"},
                    ],
                    "rows": [],
                    "total": 0,
                    "filtered": 0,
                }
            sheets_meta, rows = self._read_all_rows_unlocked(target)
            if not exists:
                # 尚未正式创建本地映射表时，展示空列表，避免把模板示例误当真实映射
                rows = []
            q = (query or "").strip().lower()
            filtered_rows = []
            for row in rows:
                if sheet_filter and row["sheet_index"] != sheet_filter:
                    continue
                if q:
                    hay = f"{row['source']} {row['code']} {row['note']} {row['sheet_name']}".lower()
                    if q not in hay:
                        continue
                filtered_rows.append(row)
            return {
                "exists": exists,
                "path": str(self.map_path),
                "sheets": [{"index": i, "name": n} for i, n, _ in sheets_meta],
                "rows": filtered_rows,
                "total": len(rows),
                "filtered": len(filtered_rows),
            }

    def _read_all_rows_unlocked(self, xlsx_path: Path) -> Tuple[List[Tuple[int, str, str]], List[Dict[str, Any]]]:
        rows: List[Dict[str, Any]] = []
        with zipfile.ZipFile(xlsx_path, "r") as z:
            sst = engine.load_shared_strings(z)
            sheets_meta = self._resolve_sheets(z)
            for s_idx, s_name, member in sheets_meta:
                sroot = ET.fromstring(z.read(member))
                for row_el in sroot.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
                    rnum = int(row_el.attrib.get("r", "0"))
                    if rnum <= 1:
                        continue
                    vals: Dict[int, str] = {}
                    for c_el in row_el.findall(f"{{{NS_MAIN}}}c"):
                        cidx, _ = engine.parse_cell_ref(c_el.attrib["r"])
                        vals[cidx] = engine.get_cell_text(c_el, sst).strip()
                    src = vals.get(1, "")
                    code = vals.get(2, "")
                    note = vals.get(3, "")
                    if not src and not code:
                        continue
                    if src in SKIP_HEADERS:
                        continue
                    rows.append({
                        "id": f"{s_idx}:{rnum}",
                        "sheet_index": s_idx,
                        "sheet_name": s_name,
                        "row_num": rnum,
                        "source": src,
                        "code": code,
                        "note": note,
                    })
        return sheets_meta, rows

    def _validate_entry(
        self,
        existing_rows: List[Dict[str, Any]],
        source: str,
        code: str,
        exclude_key: Optional[Tuple[int, int]] = None,
    ) -> Optional[Tuple[int, str]]:
        if not source or not code:
            return HTTPStatus.BAD_REQUEST, "原名称与脱敏代号均不能为空"
        if source in SKIP_HEADERS:
            return HTTPStatus.BAD_REQUEST, f"「{source}」为保留表头关键字，请填写实际实体名称"
        if source == code:
            return HTTPStatus.BAD_REQUEST, "原名称与脱敏代号不能完全相同"
        for r in existing_rows:
            if exclude_key and (r["sheet_index"], r["row_num"]) == exclude_key:
                continue
            if r["source"] == source:
                return (
                    HTTPStatus.CONFLICT,
                    f"原名称「{source}」已存在于《{r['sheet_name']}》第 {r['row_num']} 行（当前代号：{r['code']}），请直接编辑该行。",
                )
            if r["code"].lower() == code.lower():
                return (
                    HTTPStatus.CONFLICT,
                    f"拦截多对一重复代号冲突：代号「{code}」已被《{r['sheet_name']}》第 {r['row_num']} 行的「{r['source']}」占用，请更换唯一代号以保证 100% 精确还原。",
                )
        return None

    def _set_inline_cell(self, row_el: ET.Element, col_letter: str, rnum: int, text: str) -> None:
        target_ref = f"{col_letter}{rnum}"
        c_el = None
        for existing in row_el.findall(f"{{{NS_MAIN}}}c"):
            if existing.attrib.get("r") == target_ref:
                c_el = existing
                break
        if c_el is None:
            c_el = ET.SubElement(row_el, f"{{{NS_MAIN}}}c", {"r": target_ref})
        style_attr = c_el.attrib.get("s")
        c_el.attrib.clear()
        c_el.set("r", target_ref)
        if style_attr is not None:
            c_el.set("s", style_attr)
        c_el.set("t", "inlineStr")
        for ch in list(c_el):
            c_el.remove(ch)
        is_el = ET.SubElement(c_el, f"{{{NS_MAIN}}}is")
        t_el = ET.SubElement(is_el, f"{{{NS_MAIN}}}t")
        if text.startswith(" ") or text.endswith(" ") or "\n" in text:
            t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t_el.text = text

    def add_mapping(self, sheet_index: int, source: str, code: str, note: str = "") -> Tuple[int, Dict[str, Any]]:
        source = (source or "").strip()
        code = (code or "").strip()
        note = (note or "").strip()
        with self.lock:
            self.ensure_map_file()
            sheets_meta, existing = self._read_all_rows_unlocked(self.map_path)
            err = self._validate_entry(existing, source, code)
            if err:
                return err[0], {"ok": False, "error": err[1]}

            target_meta = next((s for s in sheets_meta if s[0] == sheet_index), sheets_meta[0])
            s_idx, s_name, member = target_meta
            backup_path = self._backup_map_file()

            tmp_path = self.map_path.with_suffix(".xlsx.tmp_wb")
            try:
                with zipfile.ZipFile(self.map_path, "r") as zin:
                    sroot = ET.fromstring(zin.read(member))
                    sd = sroot.find(f"{{{NS_MAIN}}}sheetData")
                    if sd is None:
                        sd = ET.SubElement(sroot, f"{{{NS_MAIN}}}sheetData")
                    existing_r = [int(r.attrib.get("r", "0")) for r in sd.findall(f"{{{NS_MAIN}}}row")]
                    new_r = max(existing_r, default=1) + 1
                    row_el = ET.SubElement(sd, f"{{{NS_MAIN}}}row", {"r": str(new_r)})
                    self._set_inline_cell(row_el, "A", new_r, source)
                    self._set_inline_cell(row_el, "B", new_r, code)
                    self._set_inline_cell(row_el, "C", new_r, note)
                    dim = sroot.find(f"{{{NS_MAIN}}}dimension")
                    if dim is not None:
                        dim.set("ref", f"A1:C{new_r}")
                    new_bytes = engine.serialize_clean_xml(sroot)

                    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                        for item in zin.infolist():
                            if item.filename == member:
                                zout.writestr(item.filename, new_bytes)
                            else:
                                zout.writestr(item.filename, zin.read(item.filename))
                os.replace(str(tmp_path), str(self.map_path))
                return HTTPStatus.OK, {
                    "ok": True,
                    "backup": backup_path.name if backup_path else None,
                    "row": {
                        "id": f"{s_idx}:{new_r}",
                        "sheet_index": s_idx,
                        "sheet_name": s_name,
                        "row_num": new_r,
                        "source": source,
                        "code": code,
                        "note": note,
                    },
                }
            except PermissionError:
                tmp_path.unlink(missing_ok=True)
                return HTTPStatus.LOCKED, {"ok": False, "error": "《脱敏映射表.xlsx》正被 Excel/WPS 打开占用，请先关闭后再保存。"}
            except Exception as exc:
                tmp_path.unlink(missing_ok=True)
                return HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": f"写入映射表失败：{exc}"}

    def update_mapping(
        self, sheet_index: int, row_num: int, source: str, code: str, note: str = ""
    ) -> Tuple[int, Dict[str, Any]]:
        source = (source or "").strip()
        code = (code or "").strip()
        note = (note or "").strip()
        with self.lock:
            if not self.map_path.exists():
                return HTTPStatus.NOT_FOUND, {"ok": False, "error": "映射表文件尚未创建"}
            sheets_meta, existing = self._read_all_rows_unlocked(self.map_path)
            err = self._validate_entry(existing, source, code, exclude_key=(sheet_index, row_num))
            if err:
                return err[0], {"ok": False, "error": err[1]}

            target_meta = next((s for s in sheets_meta if s[0] == sheet_index), None)
            if not target_meta:
                return HTTPStatus.NOT_FOUND, {"ok": False, "error": "指定工作表不存在"}
            s_idx, s_name, member = target_meta
            backup_path = self._backup_map_file()

            tmp_path = self.map_path.with_suffix(".xlsx.tmp_wb")
            try:
                with zipfile.ZipFile(self.map_path, "r") as zin:
                    sroot = ET.fromstring(zin.read(member))
                    sd = sroot.find(f"{{{NS_MAIN}}}sheetData")
                    target_row = None
                    if sd is not None:
                        for row_el in sd.findall(f"{{{NS_MAIN}}}row"):
                            if int(row_el.attrib.get("r", "0")) == row_num:
                                target_row = row_el
                                break
                    if target_row is None:
                        return HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未找到第 {row_num} 行"}
                    self._set_inline_cell(target_row, "A", row_num, source)
                    self._set_inline_cell(target_row, "B", row_num, code)
                    self._set_inline_cell(target_row, "C", row_num, note)
                    new_bytes = engine.serialize_clean_xml(sroot)

                    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                        for item in zin.infolist():
                            if item.filename == member:
                                zout.writestr(item.filename, new_bytes)
                            else:
                                zout.writestr(item.filename, zin.read(item.filename))
                os.replace(str(tmp_path), str(self.map_path))
                return HTTPStatus.OK, {
                    "ok": True,
                    "backup": backup_path.name if backup_path else None,
                    "row": {
                        "id": f"{s_idx}:{row_num}",
                        "sheet_index": s_idx,
                        "sheet_name": s_name,
                        "row_num": row_num,
                        "source": source,
                        "code": code,
                        "note": note,
                    },
                }
            except PermissionError:
                tmp_path.unlink(missing_ok=True)
                return HTTPStatus.LOCKED, {"ok": False, "error": "《脱敏映射表.xlsx》正被 Excel/WPS 打开占用，请先关闭后再保存。"}
            except Exception as exc:
                tmp_path.unlink(missing_ok=True)
                return HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": f"修改映射表失败：{exc}"}

    def delete_mapping(self, sheet_index: int, row_num: int) -> Tuple[int, Dict[str, Any]]:
        if row_num <= 1:
            return HTTPStatus.BAD_REQUEST, {"ok": False, "error": "禁止删除表头行"}
        with self.lock:
            if not self.map_path.exists():
                return HTTPStatus.NOT_FOUND, {"ok": False, "error": "映射表文件尚未创建"}
            sheets_meta, _ = self._read_all_rows_unlocked(self.map_path)
            target_meta = next((s for s in sheets_meta if s[0] == sheet_index), None)
            if not target_meta:
                return HTTPStatus.NOT_FOUND, {"ok": False, "error": "指定工作表不存在"}
            _, _, member = target_meta
            backup_path = self._backup_map_file()

            tmp_path = self.map_path.with_suffix(".xlsx.tmp_wb")
            try:
                with zipfile.ZipFile(self.map_path, "r") as zin:
                    sroot = ET.fromstring(zin.read(member))
                    sd = sroot.find(f"{{{NS_MAIN}}}sheetData")
                    found = False
                    if sd is not None:
                        for row_el in list(sd.findall(f"{{{NS_MAIN}}}row")):
                            if int(row_el.attrib.get("r", "0")) == row_num:
                                sd.remove(row_el)
                                found = True
                                break
                    if not found:
                        return HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未找到第 {row_num} 行"}
                    new_bytes = engine.serialize_clean_xml(sroot)
                    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                        for item in zin.infolist():
                            if item.filename == member:
                                zout.writestr(item.filename, new_bytes)
                            else:
                                zout.writestr(item.filename, zin.read(item.filename))
                os.replace(str(tmp_path), str(self.map_path))
                return HTTPStatus.OK, {"ok": True, "backup": backup_path.name if backup_path else None}
            except PermissionError:
                tmp_path.unlink(missing_ok=True)
                return HTTPStatus.LOCKED, {"ok": False, "error": "《脱敏映射表.xlsx》正被占用，请先关闭 Excel/WPS。"}
            except Exception as exc:
                tmp_path.unlink(missing_ok=True)
                return HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": f"删除映射失败：{exc}"}


# ---------------------------------------------------------------------------
# 工作台应用上下文
# ---------------------------------------------------------------------------

class WorkbenchApp:
    def __init__(self, base_dir: Path, port: int, web_dir: Optional[Path] = None):
        self.base_dir = base_dir.resolve()
        self.port = port
        self.web_dir = (web_dir or (RESOURCE_DIR / "web")).resolve()
        self.presets_dir = (self.base_dir / "presets") if (self.base_dir / "presets").exists() else (RESOURCE_DIR / "presets")
        self.output_root = self.base_dir / "_workbench_outputs"
        self.output_root.mkdir(parents=True, exist_ok=True)
        self.vault_path = self.base_dir / "本地还原密钥库_绝不上传.json"
        self.lock = threading.Lock()
        self.mappings = MappingManager(self.base_dir, self.lock)
        self.jobs: Dict[str, Dict[str, Any]] = {}

    def load_presets_meta(self) -> List[Dict[str, Any]]:
        result = []
        for pid, fallback_label in PRESET_ORDER:
            pfile = self.presets_dir / f"{pid}.json"
            if not pfile.exists():
                continue
            cfg = engine.load_config(pfile)
            des = cfg.get("desensitize", {})
            result.append({
                "id": pid,
                "name": cfg.get("preset_name", fallback_label),
                "split_enabled": bool(cfg.get("split_enabled", False)),
                "reversible_tokens": bool(des.get("reversible_tokens", True)),
                "mask_remark_columns": bool(des.get("mask_remark_columns", False)),
                "auto_register_new_entities": bool(des.get("auto_register_new_entities", True)),
                "scale_amounts": bool(des.get("scale_amounts", False)),
            })
        return result

    def read_vault_summary(self, reveal: bool = False) -> Dict[str, Any]:
        counts = {k: 0 for k, _ in VAULT_CATEGORIES}
        counts["OTHER"] = 0
        entries: List[Dict[str, Any]] = []
        exists = self.vault_path.exists()
        scaling_summary: Dict[str, Any] = {
            "has_factor": False,
            "project_factor": None,
            "records_count": 0,
            "masked": not reveal,
        }
        if exists:
            vault = engine.ReversibleVault(self.vault_path)
            known = {k for k, _ in VAULT_CATEGORIES}
            for tok in sorted(vault.token_to_val.keys()):
                orig = vault.token_to_val[tok]
                prefix = tok.split("-", 1)[0] if "-" in tok else "OTHER"
                cat = prefix if prefix in known else "OTHER"
                counts[cat] += 1
                entries.append({
                    "token": tok,
                    "category": cat,
                    "display_value": orig if reveal else mask_vault_value(cat, orig),
                    "masked": not reveal,
                })
            pf = vault.amount_scaling.get("project_factor")
            recs = vault.amount_scaling.get("records") or {}
            scaling_summary = {
                "has_factor": bool(pf),
                "project_factor": (f"×{pf}" if reveal else "×0.***") if pf else None,
                "records_count": len(recs),
                "masked": not reveal,
            }
        categories = [
            {"code": code, "label": label, "count": counts[code]}
            for code, label in VAULT_CATEGORIES
        ]
        if counts["OTHER"] > 0:
            categories.append({"code": "OTHER", "label": "其他代号", "count": counts["OTHER"]})
        return {
            "exists": exists,
            "path": str(self.vault_path),
            "total": sum(counts.values()),
            "counts": counts,
            "categories": categories,
            "entries": entries[:200],
            "truncated": len(entries) > 200,
            "amount_scaling": scaling_summary,
        }

    def get_status(self) -> Dict[str, Any]:
        map_info = self.mappings.list_mappings()
        vault_info = self.read_vault_summary(reveal=False)
        sys_name = platform.system()
        plat_label = "macOS" if sys_name == "Darwin" else ("Windows" if sys_name == "Windows" else sys_name)
        return {
            "ok": True,
            "app": APP_ID,
            "version": APP_VERSION,
            "host": BIND_HOST,
            "port": self.port,
            "platform": plat_label,
            "python": platform.python_version(),
            "base_dir": str(self.base_dir),
            "exact_scale_factors": list(engine.EXACT_DECIMAL_FACTORS),
            "presets": self.load_presets_meta(),
            "mapping": {
                "exists": map_info["exists"],
                "path": map_info["path"],
                "count": map_info["total"],
                "sheets": map_info["sheets"],
            },
            "vault": {
                "exists": vault_info["exists"],
                "path": vault_info["path"],
                "total": vault_info["total"],
                "counts": vault_info["counts"],
                "categories": vault_info["categories"],
                "amount_scaling": vault_info["amount_scaling"],
            },
        }

    def _get_sandbox_paths(self) -> Tuple[Path, Path]:
        sb_dir = self.output_root / "_demo_sandbox"
        sb_dir.mkdir(parents=True, exist_ok=True)
        sb_map = sb_dir / "演示沙箱映射表.xlsx"
        if not sb_map.exists():
            engine.make_mapping_template(sb_map)
        sb_vault = sb_dir / "演示沙箱还原密钥库.json"
        return sb_map, sb_vault

    def run_desensitize_job(
        self,
        files: List[Dict[str, Any]],
        preset_id: str,
        reversible_tokens: bool,
        mask_remark_columns: bool,
        split_enabled: bool,
        auto_register_new_entities: bool,
        scale_amounts: bool = False,
        amount_scale_factor: Optional[str] = None,
        sandbox: bool = False,
    ) -> Dict[str, Any]:
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        job_id = f"des_{ts}_{uuid.uuid4().hex[:6]}"
        job_dir = self.output_root / job_id
        in_dir = job_dir / "inputs"
        out_dir = job_dir / "outputs"
        in_dir.mkdir(parents=True, exist_ok=True)
        out_dir.mkdir(parents=True, exist_ok=True)

        pfile = self.presets_dir / f"{preset_id}.json"
        if not pfile.exists():
            pfile = self.presets_dir / "finance.json"
        cfg = engine.load_config(pfile)
        cfg["split_enabled"] = split_enabled
        cfg["desensitize"]["reversible_tokens"] = reversible_tokens
        cfg["desensitize"]["mask_remark_columns"] = mask_remark_columns
        cfg["desensitize"]["auto_register_new_entities"] = auto_register_new_entities
        cfg["desensitize"]["scale_amounts"] = scale_amounts
        if amount_scale_factor and str(amount_scale_factor).strip().lower() not in ("", "auto", "none", "null"):
            cfg["desensitize"]["amount_scale_factor"] = str(amount_scale_factor).strip()
        else:
            cfg["desensitize"]["amount_scale_factor"] = None

        file_results: List[Dict[str, Any]] = []
        all_download_relpaths: List[str] = []
        total_replacements = 0
        total_auto_new = 0
        total_scaled_cells = 0
        total_deep_cleaned = 0
        used_scale_factor: Optional[str] = None
        all_risks: List[str] = []
        any_img_warn = False
        any_img_present = False
        succeeded = 0
        failed = 0

        with self.lock:
            if sandbox:
                map_path, active_vault_path = self._get_sandbox_paths()
            else:
                map_path = self.mappings.ensure_map_file()
                active_vault_path = self.vault_path
            for idx, item in enumerate(files, start=1):
                fname = sanitize_filename(item["filename"], fallback=f"file_{idx}.xlsx")
                ext = Path(fname).suffix.lower()
                if ext == ".xls":
                    failed += 1
                    file_results.append({
                        "input_name": fname,
                        "ok": False,
                        "error": "暂不支持旧版 .xls 格式，请先在 Excel 或 WPS 中另存为 .xlsx 格式后再拖入。",
                        "outputs": [],
                    })
                    continue
                if ext != ".xlsx":
                    failed += 1
                    file_results.append({
                        "input_name": fname,
                        "ok": False,
                        "error": f"不支持的文件类型「{ext or '无后缀'}」，去程脱敏台仅支持 .xlsx 表格。",
                        "outputs": [],
                    })
                    continue

                src_path = in_dir / f"{idx:02d}_{fname}"
                src_path.write_bytes(item["data"])
                # 保留原始文件名作为脱敏输入名（置于独立子目录避免重名）
                clean_in_dir = in_dir / f"f{idx:02d}"
                clean_in_dir.mkdir(parents=True, exist_ok=True)
                actual_src = clean_in_dir / fname
                shutil.move(str(src_path), str(actual_src))

                sub_out = out_dir / (f"f{idx:02d}_{Path(fname).stem}" if len(files) > 1 else "result")
                try:
                    report_path = engine.process_workbook(
                        src_path=actual_src,
                        cfg=cfg,
                        map_path=map_path,
                        out_dir=sub_out,
                        sheet_index=1,
                        no_split=(not split_enabled),
                        vault_path=active_vault_path,
                    )
                    report_text = report_path.read_text(encoding="utf-8", errors="replace")
                    stats = parse_desensitize_report(report_text)

                    produced_outputs: List[Dict[str, Any]] = []
                    for p in sorted(sub_out.rglob("*.xlsx")):
                        rel = p.relative_to(out_dir).as_posix()
                        all_download_relpaths.append(rel)
                        produced_outputs.append({
                            "name": p.name,
                            "rel_path": rel,
                            "size": p.stat().st_size,
                            "download_url": f"/api/download/{job_id}/{urllib.parse.quote(rel)}",
                        })

                    rpt_rel = report_path.relative_to(out_dir).as_posix()
                    all_download_relpaths.append(rpt_rel)

                    total_replacements += stats["replacements"]
                    total_auto_new += stats["auto_new"]
                    total_scaled_cells += stats.get("scaled_cells", 0)
                    total_deep_cleaned += stats.get("deep_cleaned", 0)
                    if stats.get("scale_factor"):
                        used_scale_factor = stats["scale_factor"]
                    all_risks.extend(f"[{fname}] {w}" for w in stats["risk_warnings"])
                    if not stats["image_ok"]:
                        any_img_warn = True
                    if stats["image_status"] == "passed":
                        any_img_present = True

                    succeeded += 1
                    file_results.append({
                        "input_name": fname,
                        "ok": True,
                        "error": None,
                        "outputs": produced_outputs,
                        "report_name": report_path.name,
                        "report_download_url": f"/api/download/{job_id}/{urllib.parse.quote(rpt_rel)}",
                        "report_text": report_text,
                        "stats": stats,
                    })
                except Exception as exc:
                    failed += 1
                    file_results.append({
                        "input_name": fname,
                        "ok": False,
                        "error": f"脱敏处理失败：{exc}",
                        "outputs": [],
                    })

        image_status = "warning" if any_img_warn else ("passed" if any_img_present else "none")
        bundle_url = f"/api/download-zip/{job_id}" if all_download_relpaths else None
        primary_download_url = None
        primary_download_name = None
        all_xlsx = [o for fr in file_results if fr["ok"] for o in fr["outputs"]]
        if len(all_xlsx) == 1:
            primary_download_url = all_xlsx[0]["download_url"]
            primary_download_name = all_xlsx[0]["name"]

        result = {
            "ok": succeeded > 0,
            "mode": "desensitize",
            "sandbox": sandbox,
            "job_id": job_id,
            "output_dir": str(out_dir),
            "preset_id": preset_id,
            "preset_name": cfg.get("preset_name", preset_id),
            "total_files": len(files),
            "succeeded_count": succeeded,
            "failed_count": failed,
            "total_replacements": total_replacements,
            "auto_new_count": total_auto_new,
            "scale_amounts": scale_amounts,
            "scale_factor": used_scale_factor,
            "total_scaled_cells": total_scaled_cells,
            "total_deep_cleaned": total_deep_cleaned,
            "image_status": image_status,
            "risk_warnings": all_risks,
            "has_high_risk": len(all_risks) > 0,
            "primary_download_url": primary_download_url,
            "primary_download_name": primary_download_name,
            "bundle_download_url": bundle_url,
            "output_xlsx_count": len(all_xlsx),
            "files": file_results,
        }
        self.jobs[job_id] = {"dir": out_dir, "mode": "desensitize", "sandbox": sandbox, "created": time.time()}
        return result

    def run_restore_job(
        self,
        files: List[Dict[str, Any]],
        fuzzy_restore: bool = True,
        restore_amounts: bool = True,
        restore_text_amounts: bool = False,
        explicit_scale_factor: Optional[str] = None,
        sandbox: bool = False,
    ) -> Dict[str, Any]:
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        job_id = f"res_{ts}_{uuid.uuid4().hex[:6]}"
        job_dir = self.output_root / job_id
        in_dir = job_dir / "inputs"
        out_dir = job_dir / "outputs"
        in_dir.mkdir(parents=True, exist_ok=True)
        out_dir.mkdir(parents=True, exist_ok=True)

        file_results: List[Dict[str, Any]] = []
        all_download_relpaths: List[str] = []
        total_restored = 0
        total_exact_restored = 0
        total_fuzzy_restored = 0
        total_formula_synced = 0
        total_sheets_renamed = 0
        total_deep_restored = 0
        total_amount_restored = 0
        all_aliases: List[str] = []
        all_residuals: List[Dict[str, Any]] = []
        all_legacy: List[str] = []
        all_fuzzy_items: List[Dict[str, Any]] = []
        succeeded = 0
        failed = 0

        with self.lock:
            if sandbox:
                sb_map, sb_vault = self._get_sandbox_paths()
                active_map = sb_map if sb_map.exists() else None
                active_vault = sb_vault if sb_vault.exists() else None
            else:
                active_map = self.mappings.map_path if self.mappings.map_path.exists() else None
                active_vault = self.vault_path if self.vault_path.exists() else None

            for idx, item in enumerate(files, start=1):
                fname = sanitize_filename(item["filename"], fallback=f"restore_{idx}.xlsx")
                ext = Path(fname).suffix.lower()
                if ext == ".xls":
                    failed += 1
                    file_results.append({
                        "input_name": fname,
                        "ok": False,
                        "error": "暂不支持旧版 .xls 格式，请先另存为 .xlsx 后再还原。",
                        "outputs": [],
                    })
                    continue
                if ext != ".xlsx" and ext not in TEXT_RESTORE_EXTS:
                    failed += 1
                    file_results.append({
                        "input_name": fname,
                        "ok": False,
                        "error": f"不支持的文件类型「{ext or '无后缀'}」，回程还原台支持 .xlsx / .csv / .md / .txt。",
                        "outputs": [],
                    })
                    continue

                clean_in_dir = in_dir / f"f{idx:02d}"
                clean_in_dir.mkdir(parents=True, exist_ok=True)
                actual_src = clean_in_dir / fname
                actual_src.write_bytes(item["data"])

                sub_out = out_dir / (f"f{idx:02d}_{Path(fname).stem}" if len(files) > 1 else "result")
                try:
                    if ext == ".xlsx":
                        restored_file, report_path = engine.restore_workbook(
                            src_path=actual_src,
                            out_dir=sub_out,
                            map_path=active_map,
                            vault_path=active_vault,
                            fuzzy_restore=fuzzy_restore,
                            restore_amounts=restore_amounts,
                            explicit_scale_factor=explicit_scale_factor,
                        )
                    else:
                        restored_file, report_path = engine.restore_text_file(
                            src_path=actual_src,
                            out_dir=sub_out,
                            map_path=active_map,
                            vault_path=active_vault,
                            fuzzy_restore=fuzzy_restore,
                            restore_amounts=bool(restore_text_amounts or explicit_scale_factor),
                            explicit_scale_factor=explicit_scale_factor,
                        )
                    report_text = report_path.read_text(encoding="utf-8", errors="replace")
                    stats = parse_restore_report(report_text)

                    rel = restored_file.relative_to(out_dir).as_posix()
                    rpt_rel = report_path.relative_to(out_dir).as_posix()
                    all_download_relpaths.extend([rel, rpt_rel])

                    total_restored += stats["total_restored"]
                    total_exact_restored += stats["exact_restored"]
                    total_fuzzy_restored += stats["fuzzy_restored"]
                    total_formula_synced += stats["formula_synced"]
                    total_sheets_renamed += stats["sheets_renamed"]
                    total_deep_restored += stats["deep_restored"]
                    total_amount_restored += stats["amount_restored_cells"]
                    all_aliases.extend(f"[{fname}] {a}" for a in stats["alias_notes"])
                    for fz in stats.get("fuzzy_items", []):
                        all_fuzzy_items.append({"file": fname, **fz})
                    for r in stats["residual_suspects"]:
                        all_residuals.append({"file": fname, "token": r["token"], "count": r["count"]})
                    all_legacy.extend(f"[{fname}] {lg}" for lg in stats["legacy_mask_notes"])

                    succeeded += 1
                    file_results.append({
                        "input_name": fname,
                        "ok": True,
                        "error": None,
                        "outputs": [{
                            "name": restored_file.name,
                            "rel_path": rel,
                            "size": restored_file.stat().st_size,
                            "download_url": f"/api/download/{job_id}/{urllib.parse.quote(rel)}",
                        }],
                        "report_name": report_path.name,
                        "report_download_url": f"/api/download/{job_id}/{urllib.parse.quote(rpt_rel)}",
                        "report_text": report_text,
                        "stats": stats,
                    })
                except Exception as exc:
                    failed += 1
                    file_results.append({
                        "input_name": fname,
                        "ok": False,
                        "error": f"还原处理失败：{exc}",
                        "outputs": [],
                    })

        all_outs = [o for fr in file_results if fr["ok"] for o in fr["outputs"]]
        primary_download_url = all_outs[0]["download_url"] if len(all_outs) == 1 else None
        primary_download_name = all_outs[0]["name"] if len(all_outs) == 1 else None
        bundle_url = f"/api/download-zip/{job_id}" if all_download_relpaths else None

        result = {
            "ok": succeeded > 0,
            "mode": "restore",
            "sandbox": sandbox,
            "job_id": job_id,
            "output_dir": str(out_dir),
            "total_files": len(files),
            "succeeded_count": succeeded,
            "failed_count": failed,
            "total_restored": total_restored,
            "exact_restored": total_exact_restored,
            "fuzzy_restored": total_fuzzy_restored,
            "formula_synced": total_formula_synced,
            "sheets_renamed": total_sheets_renamed,
            "deep_restored": total_deep_restored,
            "amount_restored_cells": total_amount_restored,
            "fuzzy_items": all_fuzzy_items,
            "alias_notes": all_aliases,
            "residual_suspects": all_residuals,
            "has_residuals": len(all_residuals) > 0,
            "legacy_mask_notes": all_legacy,
            "primary_download_url": primary_download_url,
            "primary_download_name": primary_download_name,
            "bundle_download_url": bundle_url,
            "output_file_count": len(all_outs),
            "files": file_results,
        }
        self.jobs[job_id] = {"dir": out_dir, "mode": "restore", "sandbox": sandbox, "created": time.time()}
        return result

    def resolve_job_dir(self, job_id: str) -> Optional[Path]:
        if not JOB_ID_RE.match(job_id or ""):
            return None
        info = self.jobs.get(job_id)
        if info:
            return info["dir"]
        candidate = (self.output_root / job_id / "outputs").resolve()
        if str(candidate).startswith(str(self.output_root.resolve()) + os.sep) and candidate.is_dir():
            return candidate
        return None


# ---------------------------------------------------------------------------
# HTTP 请求处理器
# ---------------------------------------------------------------------------

class WorkbenchHTTPServer(ThreadingHTTPServer):
    # Windows 下 SO_REUSEADDR 允许双进程重复绑定同一端口，关闭后端口探测才可靠
    allow_reuse_address = (platform.system() != "Windows")
    daemon_threads = True

    def __init__(self, server_address: Tuple[str, int], handler_cls, app: WorkbenchApp):
        self.app = app
        super().__init__(server_address, handler_cls)


class WorkbenchHandler(BaseHTTPRequestHandler):
    server_version = f"LocalDesensitizeWorkbench/{APP_VERSION}"

    def log_message(self, format: str, *args: Any) -> None:
        if os.environ.get("WORKBENCH_QUIET") == "1":
            return
        ts = datetime.datetime.now().strftime("%H:%M:%S")
        sys.stderr.write(f"[{ts}] {self.address_string()} - {format % args}\n")

    @property
    def app(self) -> WorkbenchApp:
        return self.server.app  # type: ignore[attr-defined]

    def _send_bytes(self, status: int, data: bytes, content_type: str, extra_headers: Optional[Dict[str, str]] = None) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _send_json(self, status: int, payload: Dict[str, Any]) -> None:
        raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self._send_bytes(status, raw, "application/json; charset=utf-8")

    def _read_body(self) -> Optional[bytes]:
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": "无效的 Content-Length"})
            return None
        if length < 0 or length > MAX_UPLOAD_BYTES:
            self._send_json(HTTPStatus.REQUEST_ENTITY_TOO_LARGE, {"ok": False, "error": "上传内容超过 120 MB 上限"})
            return None
        return self.rfile.read(length) if length > 0 else b""

    def _read_json_body(self) -> Optional[Dict[str, Any]]:
        raw = self._read_body()
        if raw is None:
            return None
        try:
            obj = json.loads(raw.decode("utf-8") if raw else "{}")
            if not isinstance(obj, dict):
                raise ValueError("JSON 根节点必须是对象")
            return obj
        except Exception as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": f"无效 JSON：{exc}"})
            return None

    def do_GET(self) -> None:
        parsed = urllib.parse.urlsplit(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)

        if path in ("/", "/index.html"):
            index_file = self.app.web_dir / "index.html"
            if not index_file.exists():
                self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "未找到前端页面 web/index.html"})
                return
            self._send_bytes(HTTPStatus.OK, index_file.read_bytes(), "text/html; charset=utf-8")
            return

        if path == "/favicon.ico":
            self.send_response(HTTPStatus.NO_CONTENT)
            self.end_headers()
            return

        if path == "/api/health":
            self._send_json(HTTPStatus.OK, {
                "ok": True,
                "app": APP_ID,
                "version": APP_VERSION,
                "host": BIND_HOST,
                "port": self.app.port,
                "base_dir": str(self.app.base_dir),
                "python": platform.python_version(),
            })
            return

        if path == "/api/status":
            self._send_json(HTTPStatus.OK, self.app.get_status())
            return

        if path == "/api/demo-sample":
            demo_bytes = build_synthetic_demo_xlsx()
            dl_name = "合成演示_客户营收与毛利对账表.xlsx"
            self._send_bytes(
                HTTPStatus.OK,
                demo_bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                {"Content-Disposition": content_disposition_attachment(dl_name)},
            )
            return

        if path == "/api/mappings":
            q = (qs.get("q") or [""])[0]
            sheet_raw = (qs.get("sheet") or [""])[0]
            sheet_filter = int(sheet_raw) if sheet_raw.isdigit() else None
            data = self.app.mappings.list_mappings(query=q, sheet_filter=sheet_filter)
            self._send_json(HTTPStatus.OK, {"ok": True, **data})
            return

        if path == "/api/vault":
            reveal = (qs.get("reveal") or ["0"])[0] in ("1", "true")
            data = self.app.read_vault_summary(reveal=reveal)
            self._send_json(HTTPStatus.OK, {"ok": True, **data})
            return

        if path == "/api/vault/backup":
            if not self.app.vault_path.exists():
                self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "本机尚未生成可逆还原密钥库"})
                return
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            dl_name = f"本地还原密钥库备份_{ts}_绝不上传.json"
            self._send_bytes(
                HTTPStatus.OK,
                self.app.vault_path.read_bytes(),
                "application/json; charset=utf-8",
                {"Content-Disposition": content_disposition_attachment(dl_name)},
            )
            return

        if path == "/api/codebook/backup":
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            buf = io.BytesIO()
            with self.app.lock:
                with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    added = 0
                    if self.app.mappings.map_path.exists():
                        zf.write(self.app.mappings.map_path, arcname="脱敏映射表.xlsx")
                        added += 1
                    if self.app.vault_path.exists():
                        zf.write(self.app.vault_path, arcname="本地还原密钥库_绝不上传.json")
                        added += 1
                    zf.writestr(
                        "安全提醒_绝不上传.txt",
                        f"本地密码本备份时间：{ts}\n警告：本压缩包包含真实实体名称与敏感号映射，仅限离线加密盘备份，严禁上传公网 AI、网盘或微信群！\n",
                    )
            if added == 0:
                self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "本机尚未生成映射表或可逆密钥库，暂无可备份文件"})
                return
            dl_name = f"本地密码本离线备份_{ts}_绝不上传.zip"
            self._send_bytes(
                HTTPStatus.OK,
                buf.getvalue(),
                "application/zip",
                {"Content-Disposition": content_disposition_attachment(dl_name)},
            )
            return

        if path.startswith("/api/download-zip/"):
            job_id = path[len("/api/download-zip/"):].strip("/")
            out_dir = self.app.resolve_job_dir(job_id)
            if not out_dir:
                self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "任务目录不存在或已过期"})
                return
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for p in sorted(out_dir.rglob("*")):
                    if p.is_file():
                        zf.write(p, arcname=p.relative_to(out_dir).as_posix())
            prefix = "脱敏成品打包" if job_id.startswith("des_") else "还原成品打包"
            dl_name = f"{prefix}_{job_id}.zip"
            self._send_bytes(
                HTTPStatus.OK,
                buf.getvalue(),
                "application/zip",
                {"Content-Disposition": content_disposition_attachment(dl_name)},
            )
            return

        if path.startswith("/api/download/"):
            rest = path[len("/api/download/"):]
            parts = rest.split("/", 1)
            if len(parts) != 2:
                self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": "下载路径格式无效"})
                return
            job_id, raw_rel = parts[0], urllib.parse.unquote(parts[1])
            out_dir = self.app.resolve_job_dir(job_id)
            if not out_dir:
                self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "任务目录不存在"})
                return
            target = (out_dir / raw_rel).resolve()
            if not str(target).startswith(str(out_dir.resolve()) + os.sep) or not target.is_file():
                self._send_json(HTTPStatus.FORBIDDEN, {"ok": False, "error": "非法文件路径或文件不存在"})
                return
            ctype, _ = mimetypes.guess_type(target.name)
            if target.suffix.lower() == ".xlsx":
                ctype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            self._send_bytes(
                HTTPStatus.OK,
                target.read_bytes(),
                ctype or "application/octet-stream",
                {"Content-Disposition": content_disposition_attachment(target.name)},
            )
            return

        self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未知接口：{path}"})

    def do_POST(self) -> None:
        path = urllib.parse.urlsplit(self.path).path

        if path == "/api/desensitize":
            body = self._read_body()
            if body is None:
                return
            ctype = self.headers.get("Content-Type", "")
            try:
                fields, files = parse_multipart_form_data(ctype, body)
            except Exception as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": f"上传解析失败：{exc}"})
                return
            if not files:
                self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": "请先拖入或选择至少一份 .xlsx 表格"})
                return

            preset_id = (fields.get("preset") or ["finance"])[0].strip()
            pfile = self.app.presets_dir / f"{preset_id}.json"
            base_cfg = engine.load_config(pfile if pfile.exists() else (self.app.presets_dir / "finance.json"))
            des_def = base_cfg.get("desensitize", {})

            reversible = parse_bool_field(fields, "reversible_tokens", bool(des_def.get("reversible_tokens", True)))
            mask_remark = parse_bool_field(fields, "mask_remark_columns", bool(des_def.get("mask_remark_columns", True)))
            split_enabled = parse_bool_field(fields, "split_enabled", bool(base_cfg.get("split_enabled", False)))
            auto_reg = parse_bool_field(fields, "auto_register_new_entities", bool(des_def.get("auto_register_new_entities", True)))
            scale_amounts = parse_bool_field(fields, "scale_amounts", bool(des_def.get("scale_amounts", False)))
            scale_factor = (fields.get("amount_scale_factor") or [""])[0].strip() or None
            sandbox = parse_bool_field(fields, "sandbox", False)

            result = self.app.run_desensitize_job(
                files=files,
                preset_id=preset_id,
                reversible_tokens=reversible,
                mask_remark_columns=mask_remark,
                split_enabled=split_enabled,
                auto_register_new_entities=auto_reg,
                scale_amounts=scale_amounts,
                amount_scale_factor=scale_factor,
                sandbox=sandbox,
            )
            self._send_json(HTTPStatus.OK, result)
            return

        if path == "/api/demo-trial":
            payload = self._read_json_body()
            if payload is None:
                return
            action = str(payload.get("action", "desensitize")).strip()
            if action == "desensitize":
                demo_bytes = build_synthetic_demo_xlsx()
                result = self.app.run_desensitize_job(
                    files=[{"filename": "合成演示_客户营收与毛利对账表.xlsx", "data": demo_bytes}],
                    preset_id="finance",
                    reversible_tokens=True,
                    mask_remark_columns=True,
                    split_enabled=False,
                    auto_register_new_entities=True,
                    scale_amounts=True,
                    amount_scale_factor="0.625",
                    sandbox=True,
                )
                self._send_json(HTTPStatus.OK, result)
                return
            if action == "restore":
                src_job_id = str(payload.get("source_job_id", "")).strip()
                src_dir = self.app.resolve_job_dir(src_job_id)
                if not src_dir:
                    self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "演示脱敏结果不存在，请先点击一键演示脱敏"})
                    return
                xlsx_list = sorted(src_dir.rglob("*.xlsx"))
                if not xlsx_list:
                    self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "未找到演示脱敏表格"})
                    return
                target_xlsx = xlsx_list[0]
                result = self.app.run_restore_job(
                    files=[{"filename": target_xlsx.name, "data": target_xlsx.read_bytes()}],
                    fuzzy_restore=True,
                    restore_amounts=True,
                    sandbox=True,
                )
                self._send_json(HTTPStatus.OK, result)
                return
            self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": f"不支持的演示动作：{action}"})
            return

        if path == "/api/restore":
            body = self._read_body()
            if body is None:
                return
            ctype = self.headers.get("Content-Type", "")
            try:
                fields, files = parse_multipart_form_data(ctype, body)
            except Exception as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": f"上传解析失败：{exc}"})
                return
            if not files:
                self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": "请先拖入或选择需要还原的文件"})
                return
            fuzzy_restore = parse_bool_field(fields, "fuzzy_restore", True)
            restore_amounts = parse_bool_field(fields, "restore_amounts", True)
            restore_text_amounts = parse_bool_field(fields, "restore_text_amounts", False)
            explicit_factor = (fields.get("amount_scale_factor") or [""])[0].strip() or None
            sandbox = parse_bool_field(fields, "sandbox", False)
            result = self.app.run_restore_job(
                files=files,
                fuzzy_restore=fuzzy_restore,
                restore_amounts=restore_amounts,
                restore_text_amounts=restore_text_amounts,
                explicit_scale_factor=explicit_factor,
                sandbox=sandbox,
            )
            self._send_json(HTTPStatus.OK, result)
            return

        if path == "/api/mappings":
            payload = self._read_json_body()
            if payload is None:
                return
            try:
                sheet_idx = int(payload.get("sheet_index", 1))
            except (TypeError, ValueError):
                sheet_idx = 1
            status, resp = self.app.mappings.add_mapping(
                sheet_index=sheet_idx,
                source=str(payload.get("source", "")),
                code=str(payload.get("code", "")),
                note=str(payload.get("note", "")),
            )
            self._send_json(status, resp)
            return

        if path == "/api/open-folder":
            payload = self._read_json_body()
            if payload is None:
                return
            job_id = str(payload.get("job_id", "")).strip()
            target_kind = str(payload.get("target", "")).strip()
            if job_id:
                target_dir = self.app.resolve_job_dir(job_id)
                if not target_dir:
                    self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "未找到对应的输出文件夹"})
                    return
            elif target_kind == "base":
                target_dir = self.app.base_dir
            else:
                self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": "缺少目标目录参数"})
                return
            ok, msg = open_local_folder(target_dir)
            self._send_json(HTTPStatus.OK if ok else HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": ok, "message": msg, "path": str(target_dir)})
            return

        self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未知接口：{path}"})

    def do_PUT(self) -> None:
        path = urllib.parse.urlsplit(self.path).path
        if path == "/api/mappings":
            payload = self._read_json_body()
            if payload is None:
                return
            try:
                sheet_idx = int(payload.get("sheet_index", 1))
                row_num = int(payload.get("row_num", 0))
            except (TypeError, ValueError):
                self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": "无效的工作表序号或行号"})
                return
            status, resp = self.app.mappings.update_mapping(
                sheet_index=sheet_idx,
                row_num=row_num,
                source=str(payload.get("source", "")),
                code=str(payload.get("code", "")),
                note=str(payload.get("note", "")),
            )
            self._send_json(status, resp)
            return
        self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未知接口：{path}"})

    def do_DELETE(self) -> None:
        path = urllib.parse.urlsplit(self.path).path
        if path == "/api/mappings":
            payload = self._read_json_body()
            if payload is None:
                return
            try:
                sheet_idx = int(payload.get("sheet_index", 1))
                row_num = int(payload.get("row_num", 0))
            except (TypeError, ValueError):
                self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": "无效的工作表序号或行号"})
                return
            status, resp = self.app.mappings.delete_mapping(sheet_index=sheet_idx, row_num=row_num)
            self._send_json(status, resp)
            return
        self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未知接口：{path}"})


# ---------------------------------------------------------------------------
# 服务启动与端口探测
# ---------------------------------------------------------------------------

def check_existing_workbench(port: int, expected_base_dir: Path) -> bool:
    """检查指定回环端口是否已有同目录工作台服务在运行。"""
    url = f"http://{BIND_HOST}:{port}/api/health"
    try:
        with urllib.request.urlopen(url, timeout=0.6) as resp:
            if resp.status != 200:
                return False
            data = json.loads(resp.read().decode("utf-8"))
            if data.get("app") != APP_ID:
                return False
            return Path(data.get("base_dir", "")).resolve() == expected_base_dir.resolve()
    except Exception:
        return False


def bind_available_port(start_port: int, base_dir: Path) -> Tuple[WorkbenchHTTPServer, int]:
    """仅绑定 127.0.0.1，端口被占用时自动向上探测。"""
    last_err: Optional[Exception] = None
    for port in range(start_port, start_port + MAX_PORT_SCAN):
        app = WorkbenchApp(base_dir=base_dir, port=port)
        try:
            httpd = WorkbenchHTTPServer((BIND_HOST, port), WorkbenchHandler, app)
            return httpd, port
        except OSError as exc:
            last_err = exc
            continue
    raise RuntimeError(f"端口 {start_port}–{start_port + MAX_PORT_SCAN - 1} 均被占用：{last_err}")


def create_server(port: int = DEFAULT_PORT, base_dir: Optional[Path] = None) -> Tuple[WorkbenchHTTPServer, int]:
    return bind_available_port(port, (base_dir or BASE_DIR).resolve())


def main() -> int:
    parser = argparse.ArgumentParser(description=f"纯本地表格双向脱敏与还原工作台服务 v{APP_VERSION}（仅绑定 127.0.0.1）")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help=f"首选端口（默认 {DEFAULT_PORT}，占用时自动顺延）")
    parser.add_argument("--base-dir", default=str(BASE_DIR), help="工作台数据与密码本根目录（默认工具包目录）")
    parser.add_argument("--no-browser", action="store_true", help="启动服务但不自动打开浏览器")
    parser.add_argument("--no-reuse", action="store_true", help="即使默认端口已有运行中服务也不复用，强制另起新端口")
    args = parser.parse_args()

    base_dir = Path(args.base_dir).expanduser().resolve()

    if not args.no_reuse and check_existing_workbench(args.port, base_dir):
        url = f"http://{BIND_HOST}:{args.port}/"
        print(f"[已运行] 检测到本地脱敏工作台已在 {url} 运行，直接打开页面。")
        if not args.no_browser:
            webbrowser.open(url)
        return 0

    httpd, actual_port = bind_available_port(args.port, base_dir)
    url = f"http://{BIND_HOST}:{actual_port}/"

    print("========================================================")
    print(f"  本地表格双向脱敏与还原工作台 v{APP_VERSION}（纯本机运行）")
    print("========================================================")
    print(f"  访问地址：{url}")
    print(f"  监听范围：仅 127.0.0.1（断网可用 · 数据绝不出本机）")
    print(f"  工具目录：{base_dir}")
    print("  按 Ctrl+C 或直接关闭本窗口即可停止服务。")
    print("--------------------------------------------------------")

    if not args.no_browser:
        threading.Timer(0.4, lambda: webbrowser.open(url)).start()

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n已安全停止本地脱敏工作台服务。")
    finally:
        httpd.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
