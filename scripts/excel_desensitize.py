#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
企业通用 · 表格本地脱敏、清脏列与保图拆表引擎（零第三方依赖）
==========================================================================
适用部门：财务部、研发制造与采购部、销售招商与品牌部、人事行政部
特点：
1. 纯 Python 3 标准库实现，Windows / Mac 免 pip install，数据全程不出公司电脑；
2. 4 套部门预置配置（presets/*.json）开箱即用，支持不拆表清洗、按列精确拆表、按关键词多标签拆表；
3. 财务与人事刚需 5 项正则自动打码（18 位身份证号、18 位统一社会信用代码/税号、16–19 位银行账号、11 位手机号、电子邮箱）；
4. 映射表替换覆盖单元格文本、数值列、批注、文档作者属性（docProps/core.xml）与输出文件名；
5. 双兼容保图与保公式：支持随单元格浮动图（xl/drawings/drawing*.xml，含 <a:off y> 绝对纵坐标重算）
   与 WPS 嵌图 DISPIMG（xl/cellimages.xml）；展开共享公式、重算产品行与表尾 SUM 公式、清除过期 calcChain.xml。

用法示例：
  python3 excel_desensitize.py "财务对账表.xlsx" --config presets/finance.json --map "脱敏映射表.xlsx"
  python3 excel_desensitize.py --make-template "脱敏映射表_模板.xlsx"
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

NAMESPACES = {
    "": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "x14ac": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    "xm": "http://schemas.microsoft.com/office/excel/2006/main",
    "xr": "http://schemas.openxmlformats.org/spreadsheetml/2014/revision",
    "xr2": "http://schemas.openxmlformats.org/spreadsheetml/2015/revision2",
    "xr3": "http://schemas.openxmlformats.org/spreadsheetml/2016/revision3",
    "etc": "http://www.wps.cn/officeDocument/2017/etCustomData",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "dcmitype": "http://purl.org/dc/dcmitype/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
}
for _prefix, _uri in NAMESPACES.items():
    ET.register_namespace(_prefix, _uri)

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")
FORMULA_ROW_REF_RE = re.compile(r"(?<![A-Z0-9_])(\$?[A-Z]+\$?)(\d+)(?!\d)")

# 6 项高频敏感号正则（注意顺序：20位数电发票号、18位身份证号和税号先于银行账号执行）
INVOICE_20_RE = re.compile(r"(?<!\d)(\d{4})\d{12}(\d{4})(?!\d)")
ID_CARD_CN_RE = re.compile(
    r"(?<!\d)([1-9]\d{3})\d{2}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])(\d{3}[\dXx])(?!\d)"
)
TAX_ID_CN_RE = re.compile(
    r"(?<![A-Z0-9])(9[1239][0-9]{4}[0-9A-HJ-NPQRTUWXY]{10})([0-9A-HJ-NPQRTUWXY]{2})(?![A-Z0-9])"
)
BANK_ACCT_RE = re.compile(r"(?<!\d)(\d{4})\d{8,11}(\d{4})(?!\d)")
MOBILE_CN_RE = re.compile(r"(?<!\d)(1[3-9]\d)\d{4}(\d{4})(?!\d)")
EMAIL_RE = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")

DEFAULT_CONFIG = {
    "preset_name": "企业财务部默认配置（脱敏清洗）",
    "header_detect": {
        "max_scan_rows": 20,
        "seq_keywords": ["序号", "单号", "凭证号", "编号", "日期"],
        "split_col_keywords": ["部门", "核算主体", "区域", "物料类别"],
        "sub_header_keywords": ["借方", "贷方", "金额", "数量", "单价", "L", "W", "H", "长", "宽", "高"],
    },
    "dirty_col_rules": {
        "stop_before_regex": "^(临时草稿|核对草稿|内部批注\\d*|供应商\\s*\\d*|比价\\d*)",
        "end_after_keywords": ["备注", "说明", "摘要"],
        "manual_max_col": None,
    },
    "footer_keywords": ["合计", "总计", "小计", "总数", "制单", "复核", "审核", "审批"],
    "split_enabled": False,
    "split_mode": "exact_value",
    "fallback_category": "99_未分类",
    "split_rules": [],
    "desensitize": {
        "core_props_replacement": "DESENSITIZED",
        "header_risk_keywords": ["客户", "供应商", "收款方", "付款方", "开户行", "银行账号", "税号", "制表", "联系人"],
        "mask_mobile_cn": True,
        "mask_email": True,
        "mask_id_card_cn": True,
        "mask_tax_id_cn": True,
        "mask_bank_account": True,
        "mask_invoice_20": True,
        "reversible_tokens": False,
        "auto_register_new_entities": False,
        "entity_col_keywords": [
            "购买方名称", "购买方", "购方名称", "客户名称", "客户",
            "销方名称", "销售方名称", "收款方", "付款方", "对方户名", "对方名称", "单位名称",
        ],
        "mask_remark_columns": False,
        "remark_col_keywords": ["备注", "附注", "摘要"],
    },
}


def deep_merge(base: dict, override: dict) -> dict:
    out = dict(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out


def load_config(config_path: Optional[Path]) -> dict:
    if config_path and config_path.exists():
        return deep_merge(DEFAULT_CONFIG, json.loads(config_path.read_text(encoding="utf-8")))
    default_preset = Path(__file__).resolve().parent.parent / "presets" / "finance.json"
    if default_preset.exists():
        return deep_merge(DEFAULT_CONFIG, json.loads(default_preset.read_text(encoding="utf-8")))
    return dict(DEFAULT_CONFIG)


def col_to_idx(col_str: str) -> int:
    n = 0
    for ch in col_str:
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(idx: int) -> str:
    chars = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))


def parse_cell_ref(ref: str) -> Tuple[int, int]:
    m = CELL_REF_RE.match(ref)
    if not m:
        raise ValueError(f"非法单元格引用: {ref}")
    return col_to_idx(m.group(1)), int(m.group(2))


def parse_range_ref(ref: str) -> Tuple[int, int, int, int]:
    parts = ref.split(":")
    c1, r1 = parse_cell_ref(parts[0])
    if len(parts) == 2:
        c2, r2 = parse_cell_ref(parts[1])
    else:
        c2, r2 = c1, r1
    return c1, r1, c2, r2


def serialize_clean_xml(root: ET.Element, default_ns: Optional[str] = None) -> bytes:
    raw = ET.tostring(root, encoding="utf-8", xml_declaration=True).decode("utf-8")
    if default_ns and "xmlns:ns0=" in raw:
        raw = raw.replace("<ns0:", "<").replace("</ns0:", "</").replace("xmlns:ns0=", "xmlns=")
    return raw.encode("utf-8")


def load_shared_strings(z: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    out = []
    for si in root.findall(f"{{{NS_MAIN}}}si"):
        out.append("".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t")))
    return out


def get_cell_text(c_elem: ET.Element, sst: List[str]) -> str:
    t = c_elem.attrib.get("t", "")
    v = c_elem.find(f"{{{NS_MAIN}}}v")
    if t == "s" and v is not None and v.text is not None:
        idx = int(v.text)
        return sst[idx] if 0 <= idx < len(sst) else ""
    if t == "inlineStr":
        return "".join(x.text or "" for x in c_elem.iter(f"{{{NS_MAIN}}}t"))
    if v is not None and v.text is not None:
        return v.text
    return ""


def load_mapping_file(map_path: Optional[Path]) -> List[Tuple[str, str]]:
    if not map_path or not map_path.exists():
        return []
    skip_headers = {"客户全称", "供应商全称", "原名称", "敏感名称", "原实体名称", "主体/银行全称", "经销商全称"}
    pairs: Dict[str, str] = {}
    if map_path.suffix.lower() == ".csv":
        with map_path.open("r", encoding="utf-8-sig", newline="") as f:
            for row in csv.reader(f):
                if len(row) >= 2:
                    src, dst = row[0].strip(), row[1].strip()
                    if src and dst and src not in skip_headers:
                        pairs[src] = dst
    elif map_path.suffix.lower() == ".xlsx":
        with zipfile.ZipFile(map_path) as z:
            sst = load_shared_strings(z)
            sheet_files = sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
            for sf in sheet_files:
                sroot = ET.fromstring(z.read(sf))
                for row in sroot.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
                    rnum = int(row.attrib.get("r", "0"))
                    if rnum <= 1:
                        continue
                    row_vals: Dict[int, str] = {}
                    for c in row.findall(f"{{{NS_MAIN}}}c"):
                        cidx, _ = parse_cell_ref(c.attrib["r"])
                        row_vals[cidx] = get_cell_text(c, sst).strip()
                    src, dst = row_vals.get(1, ""), row_vals.get(2, "")
                    if src and dst and src not in skip_headers:
                        pairs[src] = dst
    return sorted(pairs.items(), key=lambda kv: len(kv[0]), reverse=True)


_PERSON_SUFFIX_RE = re.compile(r"[（(]个人[）)]$")
_ALREADY_MASKED_RE = re.compile(
    r"^(?:KH|GR|GYS|JXS|ZT|YH|ID|FP|TAX|BANK|TEL|MAIL|BZ|HC)-\w+$|^主体[A-Z]$|^TAX-|^\d+(?:\.\d+)?$|\*{3,}|^\[.*\]$",
    re.IGNORECASE,
)


class ReversibleVault:
    """本地可逆脱敏密钥库（仅存本机工具目录，绝不上传公网 AI）。
    为 6 类敏感号码与备注生成唯一确定性代号（FP-0001 / TAX-0001 / BANK-0001 等），
    使脱敏后的表格在 AI 加工完毕后可以 100% 无损还原。
    """

    def __init__(self, vault_path: Path):
        self.vault_path = vault_path
        self.val_to_token: Dict[str, Dict[str, str]] = {}
        self.token_to_val: Dict[str, str] = {}
        self.counters: Dict[str, int] = {}
        self.dirty = False
        self._load()

    def _load(self) -> None:
        if not self.vault_path.exists():
            return
        try:
            data = json.loads(self.vault_path.read_text(encoding="utf-8"))
            self.token_to_val = dict(data.get("token_to_val", {}))
            self.counters = {k: int(v) for k, v in data.get("counters", {}).items()}
            raw_v2t = data.get("val_to_token", {})
            for prefix, mapping in raw_v2t.items():
                if isinstance(mapping, dict):
                    self.val_to_token[prefix] = dict(mapping)
            # 兜底重建 val_to_token 与 counters，防止手工编辑不一致
            for tok, orig in self.token_to_val.items():
                m = re.match(r"^([A-Z]+)-(\d+)$", tok)
                if m:
                    prefix, num = m.group(1), int(m.group(2))
                    self.val_to_token.setdefault(prefix, {}).setdefault(orig, tok)
                    if num > self.counters.get(prefix, 0):
                        self.counters[prefix] = num
        except Exception:
            pass

    def get_or_create(self, prefix: str, original_value: str) -> str:
        bucket = self.val_to_token.setdefault(prefix, {})
        existing = bucket.get(original_value)
        if existing:
            return existing
        nxt = self.counters.get(prefix, 0) + 1
        while f"{prefix}-{nxt:04d}" in self.token_to_val:
            nxt += 1
        token = f"{prefix}-{nxt:04d}"
        self.counters[prefix] = nxt
        bucket[original_value] = token
        self.token_to_val[token] = original_value
        self.dirty = True
        return token

    def save(self) -> Optional[str]:
        if not self.dirty:
            return None
        tmp_path = self.vault_path.with_suffix(".json.tmp")
        try:
            self.vault_path.parent.mkdir(parents=True, exist_ok=True)
            payload = {
                "version": 1,
                "warning": "本文件为本地可逆脱敏还原密钥库，严禁上传公网 AI 或发送外网群聊。",
                "counters": self.counters,
                "token_to_val": self.token_to_val,
                "val_to_token": self.val_to_token,
            }
            tmp_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            os.replace(str(tmp_path), str(self.vault_path))
            self.dirty = False
            return None
        except Exception as exc:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except OSError:
                    pass
            return f"保存可逆密钥库失败（{exc}）"
_ORG_KEYWORDS = (
    "公司", "有限", "集团", "企业", "实业", "贸易", "商贸", "科技", "工程", "建筑", "建设",
    "物业", "装饰", "材料", "物流", "投资", "担保", "典当", "贷款", "银行", "支行", "分行",
    "厂", "店", "行", "部", "社", "局", "院", "所", "中心", "学校", "医院", "协会", "委员会",
    "事务所", "合伙", "合作社", "酒店", "茶楼", "超市", "加油站", "养殖场", "服务部", "购销部",
    "经营部", "家具", "家居", "五金", "机械", "电子", "塑胶", "纸业", "农业", "林业", "水产",
    "汽车", "医药", "服饰", "建材", "制冷", "电梯", "通讯", "广告", "传媒", "文化", "旅游",
    "环保", "通风", "电力", "金属", "石材", "包装", "印刷", "机电", "设备", "电器", "园林",
    "绿化", "劳务", "保安", "饲料", "纺织", "新能源", "置业", "房地产", "发展", "控股", "咨询",
)


def _is_person_name(name: str) -> bool:
    if _PERSON_SUFFIX_RE.search(name):
        return True
    if any(k in name for k in _ORG_KEYWORDS):
        return False
    # 纯中文 2-4 字视为自然人姓名
    if re.fullmatch(r"[\u4e00-\u9fff·]{2,4}", name):
        return True
    return False


def _append_rows_to_xlsx_sheet1(map_path: Path, new_rows: List[Tuple[str, str, str]]) -> Optional[str]:
    """纯标准库将新增映射行安全追加到映射表 sheet1.xml 末尾。返回 None 表示成功，否则返回错误提示。"""
    if not new_rows:
        return None
    tmp_path = map_path.with_suffix(".xlsx.tmp_append")
    try:
        with zipfile.ZipFile(map_path, "r") as zin:
            s1_name = "xl/worksheets/sheet1.xml"
            if s1_name not in zin.namelist():
                return "映射表缺少 sheet1.xml，未写回"
            s1_root = ET.fromstring(zin.read(s1_name))
            sd = s1_root.find(f"{{{NS_MAIN}}}sheetData")
            if sd is None:
                return "映射表 sheet1 缺少 sheetData，未写回"
            existing_rows = sd.findall(f"{{{NS_MAIN}}}row")
            max_r = max((int(r.attrib.get("r", "0")) for r in existing_rows), default=1)
            for src, dst, note in new_rows:
                max_r += 1
                row_el = ET.SubElement(sd, f"{{{NS_MAIN}}}row", {"r": str(max_r)})
                for col_l, val in (("A", src), ("B", dst), ("C", note)):
                    c_el = ET.SubElement(row_el, f"{{{NS_MAIN}}}c", {"r": f"{col_l}{max_r}", "t": "inlineStr"})
                    is_el = ET.SubElement(c_el, f"{{{NS_MAIN}}}is")
                    t_el = ET.SubElement(is_el, f"{{{NS_MAIN}}}t")
                    t_el.text = val
            dim = s1_root.find(f"{{{NS_MAIN}}}dimension")
            if dim is not None:
                dim.set("ref", f"A1:C{max_r}")
            new_s1_bytes = serialize_clean_xml(s1_root)

            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename == s1_name:
                        zout.writestr(item.filename, new_s1_bytes)
                    else:
                        zout.writestr(item.filename, zin.read(item.filename))
        os.replace(str(tmp_path), str(map_path))
        return None
    except PermissionError:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        return f"映射表《{map_path.name}》正被 Excel/WPS 打开占用，新增 {len(new_rows)} 条已在本轮脱敏中生效，但未能写回文件；关闭映射表后下次运行会自动保存。"
    except Exception as exc:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        return f"自动写回映射表失败（{exc}），新增 {len(new_rows)} 条已在本轮脱敏中生效。"


def auto_discover_and_append_mappings(
    src_path: Path,
    map_path: Optional[Path],
    mappings: List[Tuple[str, str]],
    desens_cfg: dict,
) -> Tuple[List[Tuple[str, str]], List[Tuple[str, str, str]], Optional[str]]:
    """扫描全工作簿所有 Sheet 的客户/购买方/对方名称列，对未收录实体自动顺延 KH-/GR- 编号并写回映射表。"""
    if not desens_cfg.get("auto_register_new_entities", False):
        return mappings, [], None

    entity_kws = desens_cfg.get(
        "entity_col_keywords",
        ["购买方名称", "购买方", "购方名称", "客户名称", "客户", "销方名称", "销售方名称", "收款方", "付款方", "对方户名", "对方名称", "单位名称"],
    )
    skip_vals = {"合计", "总计", "小计", "总数", "无", "空", "-", "--", "—", "/", "N/A", "NA"}

    existing_map: Dict[str, str] = dict(mappings)
    max_kh = 0
    max_gr = 0
    for dst in existing_map.values():
        m_kh = re.match(r"^KH-(\d+)$", dst)
        if m_kh:
            max_kh = max(max_kh, int(m_kh.group(1)))
        m_gr = re.match(r"^GR-(\d+)$", dst)
        if m_gr:
            max_gr = max(max_gr, int(m_gr.group(1)))

    discovered_order: List[str] = []
    seen_new: Set[str] = set()

    with zipfile.ZipFile(src_path, "r") as z:
        sst = load_shared_strings(z)
        sheet_files = sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
        for sf in sheet_files:
            sroot = ET.fromstring(z.read(sf))
            entity_cols: Set[int] = set()
            header_r = 0
            all_rows = sroot.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row")
            for row in all_rows:
                rnum = int(row.attrib.get("r", "0"))
                if rnum > 20:
                    break
                row_hits: Set[int] = set()
                for c in row.findall(f"{{{NS_MAIN}}}c"):
                    cidx, _ = parse_cell_ref(c.attrib["r"])
                    txt = get_cell_text(c, sst).strip()
                    if txt and any(k == txt or (len(k) >= 2 and k in txt and len(txt) <= 12) for k in entity_kws):
                        # 排除“客户编号/客户类型/客户经理/购买方税号/购方识别号”等非名称列
                        if any(ex in txt for ex in ("税号", "识别号", "编号", "代号", "类型", "地址", "电话", "账号", "开户行")):
                            continue
                        row_hits.add(cidx)
                if row_hits:
                    entity_cols = row_hits
                    header_r = rnum
                    break
            if not entity_cols:
                continue
            for row in all_rows:
                rnum = int(row.attrib.get("r", "0"))
                if rnum <= header_r:
                    continue
                for c in row.findall(f"{{{NS_MAIN}}}c"):
                    cidx, _ = parse_cell_ref(c.attrib["r"])
                    if cidx not in entity_cols:
                        continue
                    val = get_cell_text(c, sst).strip()
                    if not val or len(val) < 2 or val in skip_vals:
                        continue
                    if _ALREADY_MASKED_RE.search(val):
                        continue
                    if val in existing_map or val in seen_new:
                        continue
                    seen_new.add(val)
                    discovered_order.append(val)

    if not discovered_order:
        return mappings, [], None

    new_rows: List[Tuple[str, str, str]] = []
    for name in discovered_order:
        if name in existing_map:
            continue
        if _is_person_name(name):
            base_name = _PERSON_SUFFIX_RE.sub("", name).strip()
            if base_name and base_name in existing_map:
                code = existing_map[base_name]
            else:
                max_gr += 1
                code = f"GR-{max_gr:03d}"
            existing_map[name] = code
            new_rows.append((name, code, "自动识别新增个人客户"))
            if base_name and base_name != name and base_name not in existing_map:
                existing_map[base_name] = code
                new_rows.append((base_name, code, "自动识别新增个人客户（无后缀同步）"))
        else:
            max_kh += 1
            code = f"KH-{max_kh:03d}"
            existing_map[name] = code
            new_rows.append((name, code, "自动识别新增企业客户"))

    write_warn: Optional[str] = None
    if map_path and map_path.exists() and map_path.suffix.lower() == ".xlsx":
        write_warn = _append_rows_to_xlsx_sheet1(map_path, new_rows)
    elif map_path and not map_path.exists() and map_path.suffix.lower() == ".xlsx":
        make_mapping_template(map_path)
        write_warn = _append_rows_to_xlsx_sheet1(map_path, new_rows)

    updated_mappings = sorted(existing_map.items(), key=lambda kv: len(kv[0]), reverse=True)
    return updated_mappings, new_rows, write_warn


def mask_remark_cells_in_sheet(
    sheet_root: ET.Element,
    sst: List[str],
    desens_cfg: dict,
    hit_counter: Dict[str, int],
    vault: Optional[ReversibleVault] = None,
) -> None:
    """对工作表中表头为“备注/附注/摘要”的数据列做隐私脱敏（保留合计行与红冲状态提示；启用可逆模式时生成唯一可还原代号）。"""
    if not desens_cfg.get("mask_remark_columns", False):
        return
    remark_kws = desens_cfg.get("remark_col_keywords", ["备注", "附注", "摘要"])
    footer_skip = {"合计", "总计", "小计", "总数", "本月销售额", "免税销售", "进项税", "转出"}
    use_rev = bool(desens_cfg.get("reversible_tokens", False)) and (vault is not None)

    all_rows = sheet_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row")
    remark_cols: Set[int] = set()
    header_r = 0
    for row in all_rows:
        rnum = int(row.attrib.get("r", "0"))
        if rnum > 20:
            break
        hits: Set[int] = set()
        for c in row.findall(f"{{{NS_MAIN}}}c"):
            cidx, _ = parse_cell_ref(c.attrib["r"])
            txt = get_cell_text(c, sst).strip()
            if txt and any(txt == k or (k in txt and len(txt) <= 8) for k in remark_kws):
                hits.add(cidx)
        if hits:
            remark_cols = hits
            header_r = rnum
            break

    if not remark_cols:
        return

    masked_cnt = 0
    for row in all_rows:
        rnum = int(row.attrib.get("r", "0"))
        if rnum <= header_r:
            continue
        for c in row.findall(f"{{{NS_MAIN}}}c"):
            cidx, _ = parse_cell_ref(c.attrib["r"])
            if cidx not in remark_cols:
                continue
            if c.find(f"{{{NS_MAIN}}}f") is not None:
                continue
            txt = get_cell_text(c, sst).strip()
            if not txt or txt in footer_skip:
                continue
            if use_rev and vault is not None:
                if "红冲" in txt or "红字" in txt:
                    tok = vault.get_or_create("HC", txt)
                    replacement = f"[红冲备注:{tok}]"
                else:
                    tok = vault.get_or_create("BZ", txt)
                    replacement = f"[备注:{tok}]"
            else:
                replacement = "[红冲说明已脱敏]" if ("红冲" in txt or "红字" in txt) else "[备注已脱敏]"
            for child in list(c):
                c.remove(child)
            c.set("t", "inlineStr")
            is_el = ET.SubElement(c, f"{{{NS_MAIN}}}is")
            t_el = ET.SubElement(is_el, f"{{{NS_MAIN}}}t")
            t_el.text = replacement
            masked_cnt += 1

    if masked_cnt:
        key = "[备注列可逆代号脱敏]" if use_rev else "[备注列隐私清空]"
        hit_counter[key] = hit_counter.get(key, 0) + masked_cnt


def apply_replacements(
    text: str,
    mappings: List[Tuple[str, str]],
    desens_cfg: dict,
    hit_counter: Dict[str, int],
    vault: Optional[ReversibleVault] = None,
) -> str:
    if not text:
        return text
    out = text
    for src, dst in mappings:
        if src in out:
            count = out.count(src)
            out = out.replace(src, dst)
            hit_counter[f"{src} -> {dst}"] = hit_counter.get(f"{src} -> {dst}", 0) + count

    use_rev = bool(desens_cfg.get("reversible_tokens", False)) and (vault is not None)

    def _sub_regex(pattern: re.Pattern, prefix: str, mask_repl: str, label: str, s: str) -> str:
        if use_rev and vault is not None:
            cnt = 0

            def _tok_fn(m: re.Match) -> str:
                nonlocal cnt
                cnt += 1
                return vault.get_or_create(prefix, m.group(0))

            res = pattern.sub(_tok_fn, s)
            if cnt:
                hit_counter[f"{label}(可逆)"] = hit_counter.get(f"{label}(可逆)", 0) + cnt
            return res
        res, n = pattern.subn(mask_repl, s)
        if n:
            hit_counter[label] = hit_counter.get(label, 0) + n
        return res

    if desens_cfg.get("mask_invoice_20"):
        out = _sub_regex(INVOICE_20_RE, "FP", r"\1************\2", "[正则]20位数电发票号码", out)
    if desens_cfg.get("mask_id_card_cn"):
        out = _sub_regex(ID_CARD_CN_RE, "ID", r"\1**********\2", "[正则]18位身份证号", out)
    if desens_cfg.get("mask_tax_id_cn"):
        out = _sub_regex(TAX_ID_CN_RE, "TAX", r"TAX-****\2", "[正则]统一社会信用代码/税号", out)
    if desens_cfg.get("mask_bank_account"):
        out = _sub_regex(BANK_ACCT_RE, "BANK", r"\1********\2", "[正则]银行账号(16-19位)", out)
    if desens_cfg.get("mask_mobile_cn"):
        out = _sub_regex(MOBILE_CN_RE, "TEL", r"\1****\2", "[正则]中国大陆手机号", out)
    if desens_cfg.get("mask_email"):
        out = _sub_regex(EMAIL_RE, "MAIL", "EMAIL-****", "[正则]电子邮箱", out)
    return out


def desensitize_shared_strings(
    xml_bytes: bytes,
    mappings: List[Tuple[str, str]],
    desens_cfg: dict,
    hit_counter: Dict[str, int],
    vault: Optional[ReversibleVault] = None,
) -> bytes:
    has_regex = any(
        desens_cfg.get(k)
        for k in ("mask_invoice_20", "mask_mobile_cn", "mask_email", "mask_id_card_cn", "mask_tax_id_cn", "mask_bank_account")
    )
    if not mappings and not has_regex:
        return xml_bytes
    root = ET.fromstring(xml_bytes)
    for si in root.findall(f"{{{NS_MAIN}}}si"):
        full_text = "".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t"))
        new_text = apply_replacements(full_text, mappings, desens_cfg, hit_counter, vault=vault)
        if new_text != full_text:
            for child in list(si):
                si.remove(child)
            t_elem = ET.SubElement(si, f"{{{NS_MAIN}}}t")
            if new_text.startswith(" ") or new_text.endswith(" ") or "\n" in new_text:
                t_elem.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t_elem.text = new_text
    return serialize_clean_xml(root)


def desensitize_core_props(
    xml_bytes: bytes,
    mappings: List[Tuple[str, str]],
    desens_cfg: dict,
    hit_counter: Dict[str, int],
    vault: Optional[ReversibleVault] = None,
) -> bytes:
    root = ET.fromstring(xml_bytes)
    placeholder = desens_cfg.get("core_props_replacement", "DESENSITIZED")
    for elem in root.iter():
        tag_local = elem.tag.split("}")[-1]
        if elem.text and elem.text.strip():
            elem.text = apply_replacements(elem.text, mappings, desens_cfg, hit_counter, vault=vault)
            if tag_local in ("creator", "lastModifiedBy"):
                elem.text = placeholder
    return serialize_clean_xml(root)


def shift_formula_by_delta(formula: str, col_delta: int, row_delta: int) -> str:
    def _repl(m: re.Match) -> str:
        col_part, row_part = m.group(1), m.group(2)
        col_abs = col_part.startswith("$")
        col_letters = col_part.lstrip("$").rstrip("$")
        row_abs = col_part.endswith("$")
        c_idx = col_to_idx(col_letters)
        r_idx = int(row_part)
        if not col_abs:
            c_idx += col_delta
        if not row_abs:
            r_idx += row_delta
        return ("$" if col_abs else "") + idx_to_col(max(1, c_idx)) + ("$" if row_abs else "") + str(max(1, r_idx))

    return FORMULA_ROW_REF_RE.sub(_repl, formula)


def expand_shared_formulas(sheet_root: ET.Element) -> None:
    masters: Dict[str, Tuple[int, int, str]] = {}
    for c in sheet_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row/{{{NS_MAIN}}}c"):
        f = c.find(f"{{{NS_MAIN}}}f")
        if f is None:
            continue
        if f.attrib.get("t") == "shared":
            si = f.attrib.get("si", "")
            c_idx, r_idx = parse_cell_ref(c.attrib["r"])
            if f.text and f.text.strip():
                masters[si] = (c_idx, r_idx, f.text.strip())
                f.attrib.pop("t", None)
                f.attrib.pop("ref", None)
                f.attrib.pop("si", None)
            elif si in masters:
                mc, mr, mformula = masters[si]
                f.text = shift_formula_by_delta(mformula, c_idx - mc, r_idx - mr)
                f.attrib.pop("t", None)
                f.attrib.pop("si", None)


def rewrite_row_formula(formula: str, old_r: int, new_r: int) -> str:
    if old_r == new_r:
        return formula

    def _repl(m: re.Match) -> str:
        col_part, row_part = m.group(1), m.group(2)
        return f"{col_part}{new_r}" if int(row_part) == old_r else m.group(0)

    return FORMULA_ROW_REF_RE.sub(_repl, formula)


def rewrite_footer_sum_formula(formula: str, data_start: int, orig_last_prod: int, new_last_prod: int) -> str:
    pattern = re.compile(
        rf"(\bSUM\(\s*\$?[A-Z]+\$?){data_start}(:\$?[A-Z]+\$?){orig_last_prod}(\s*\))",
        re.IGNORECASE,
    )
    return pattern.sub(rf"\g<1>{data_start}\g<2>{new_last_prod}\g<3>", formula)


def compute_row_y_emus(sheet_root: ET.Element, max_row: int) -> Dict[int, int]:
    sfp = sheet_root.find(f"{{{NS_MAIN}}}sheetFormatPr")
    default_ht = float(sfp.attrib.get("defaultRowHeight", "13.5")) if sfp is not None else 13.5
    ht_map: Dict[int, float] = {}
    for row in sheet_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
        rnum = int(row.attrib["r"])
        if "ht" in row.attrib:
            try:
                ht_map[rnum] = float(row.attrib["ht"])
            except ValueError:
                pass
    y_map: Dict[int, int] = {}
    cum_emu = 0
    for r in range(1, max_row + 1):
        y_map[r] = cum_emu
        cum_emu += int(round(ht_map.get(r, default_ht) * 12700))
    return y_map


def resolve_sheet_and_drawings(z: zipfile.ZipFile, sheet_index: int) -> Tuple[str, List[str]]:
    sheet_path = f"xl/worksheets/sheet{sheet_index}.xml"
    if sheet_path not in z.namelist():
        avail = sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
        raise RuntimeError(f"找不到工作表 {sheet_path}（当前文件包含：{avail}）")

    rels_path = f"xl/worksheets/_rels/sheet{sheet_index}.xml.rels"
    drawings: List[str] = []
    if rels_path in z.namelist():
        rroot = ET.fromstring(z.read(rels_path))
        for rel in rroot:
            if "drawing" in rel.attrib.get("Type", "").lower():
                target = rel.attrib.get("Target", "")
                norm = os.path.normpath(os.path.join("xl/worksheets", target)).replace("\\", "/")
                if norm in z.namelist():
                    drawings.append(norm)
    return sheet_path, drawings


def detect_table_structure(
    sheet_root: ET.Element,
    sst: List[str],
    cfg: dict,
    manual_max_col: Optional[int] = None,
    manual_split_col: Optional[str] = None,
) -> dict:
    hcfg = cfg["header_detect"]
    dcfg = cfg["dirty_col_rules"]
    max_scan = int(hcfg.get("max_scan_rows", 20))
    seq_kws = hcfg.get("seq_keywords", ["序号"])
    split_kws = [manual_split_col] if manual_split_col else hcfg.get("split_col_keywords", [])
    sub_kws = [k.upper() for k in hcfg.get("sub_header_keywords", [])]
    stop_re = re.compile(dcfg["stop_before_regex"], re.IGNORECASE) if dcfg.get("stop_before_regex") else None
    end_after_kws = dcfg.get("end_after_keywords", ["备注"])
    footer_kws = tuple(cfg.get("footer_keywords", []))

    rows_map: Dict[int, Dict[int, str]] = {}
    for row in sheet_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
        rnum = int(row.attrib["r"])
        vals: Dict[int, str] = {}
        for c in row.findall(f"{{{NS_MAIN}}}c"):
            cidx, _ = parse_cell_ref(c.attrib["r"])
            txt = get_cell_text(c, sst).strip()
            if txt:
                vals[cidx] = txt
        if vals:
            rows_map[rnum] = vals

    header_row = None
    split_col = None
    seq_col = 1

    for rnum in sorted(rows_map.keys()):
        if rnum > max_scan:
            break
        vals = rows_map[rnum]
        seq_hits = [c for c, v in vals.items() if any(k.lower() in v.lower() for k in seq_kws)]
        split_hits = []
        if manual_split_col and manual_split_col.isdigit():
            split_hits = [int(manual_split_col)]
        elif split_kws:
            split_hits = [c for c, v in vals.items() if any(k.lower() in v.lower() for k in split_kws)]
        if seq_hits and split_hits:
            header_row = rnum
            seq_col = seq_hits[0]
            split_col = split_hits[0]
            break

    if header_row is None:
        for rnum in sorted(rows_map.keys()):
            if rnum > max_scan:
                break
            vals = rows_map[rnum]
            seq_hits = [c for c, v in vals.items() if any(k.lower() in v.lower() for k in seq_kws)]
            if seq_hits and len(vals) >= 3:
                header_row = rnum
                seq_col = seq_hits[0]
                if manual_split_col and manual_split_col.isdigit():
                    split_col = int(manual_split_col)
                break

    if header_row is None:
        candidates = [(len(v), r) for r, v in rows_map.items() if r <= max_scan]
        if not candidates:
            raise RuntimeError("工作表为空，无法识别表头行。")
        _, header_row = max(candidates)
        seq_col = min(rows_map[header_row].keys())

    sub_vals = rows_map.get(header_row + 1, {})
    has_sub_header = any(v.strip().upper() in sub_kws for v in sub_vals.values()) and len(sub_vals) <= max(
        len(rows_map[header_row]), 10
    )
    if re.match(r"^\d+$", sub_vals.get(seq_col, "").strip()):
        has_sub_header = False
    data_start = header_row + 2 if has_sub_header else header_row + 1

    eff_manual_max = manual_max_col if manual_max_col is not None else dcfg.get("manual_max_col")
    if eff_manual_max:
        max_core_col = int(eff_manual_max)
    else:
        header_vals = rows_map[header_row]
        max_core_col = max(header_vals.keys())
        if stop_re:
            for c in sorted(header_vals.keys()):
                if stop_re.match(header_vals[c].strip()):
                    max_core_col = min(max_core_col, c - 1)
                    break
        remark_cols = [c for c, v in header_vals.items() if c <= max_core_col and any(k in v for k in end_after_kws)]
        if remark_cols:
            last_remark = max(remark_cols)
            after_cols = [c for c in header_vals.keys() if last_remark < c <= max_core_col]
            if not after_cols:
                max_core_col = last_remark
        if has_sub_header and stop_re:
            for c in sorted(sub_vals.keys()):
                if c <= max_core_col and stop_re.match(sub_vals[c].strip()):
                    max_core_col = min(max_core_col, c - 1)
                    break
        for mc in sheet_root.findall(f".//{{{NS_MAIN}}}mergeCells/{{{NS_MAIN}}}mergeCell"):
            c1, r1, c2, r2 = parse_range_ref(mc.attrib["ref"])
            if r1 == header_row and c1 <= max_core_col < c2 <= max_core_col + 3:
                max_core_col = c2

    all_rows_sorted = sorted(int(r.attrib["r"]) for r in sheet_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"))
    product_rows: List[int] = []
    footer_rows: List[int] = []
    in_footer = False

    for rnum in all_rows_sorted:
        if rnum < data_start:
            continue
        vals = rows_map.get(rnum, {})
        core_vals = {c: v for c, v in vals.items() if c <= max_core_col}
        if not core_vals:
            continue
        row_joined = " ".join(core_vals.values())
        if not in_footer and footer_kws and any(k in row_joined for k in footer_kws):
            in_footer = True
        if in_footer:
            footer_rows.append(rnum)
        else:
            seq_txt = core_vals.get(seq_col, "").strip()
            split_txt = core_vals.get(split_col, "").strip() if split_col else ""
            if re.match(r"^\d+$", seq_txt) or split_txt or len(core_vals) >= 3:
                product_rows.append(rnum)

    return {
        "header_row": header_row,
        "data_start": data_start,
        "seq_col": seq_col,
        "split_col": split_col,
        "max_core_col": max_core_col,
        "product_rows": product_rows,
        "footer_rows": footer_rows,
        "rows_map": rows_map,
    }


def classify_row(cell_text: str, cfg: dict) -> List[str]:
    mode = cfg.get("split_mode", "exact_value")
    fallback = cfg.get("fallback_category", "99_未分类")
    txt = (cell_text or "").strip()
    if mode == "exact_value":
        if not txt:
            return [fallback]
        safe = re.sub(r"[\\/:*?\"<>|\s]+", "_", txt)[:32]
        return [safe or fallback]

    low = txt.lower()
    matched = []
    for rule in cfg.get("split_rules", []):
        cat_name, keywords = rule[0], rule[1]
        if any(str(kw).lower() in low for kw in keywords):
            matched.append(cat_name)
    return matched if matched else [fallback]


def inspect_images_in_zip(z: zipfile.ZipFile, drawing_files: List[str], max_core_col: int) -> dict:
    drawing_anchors: List[Tuple[int, int]] = []
    for df in drawing_files:
        root = ET.fromstring(z.read(df))
        for tag in (f"{{{NS_XDR}}}twoCellAnchor", f"{{{NS_XDR}}}oneCellAnchor"):
            for anc in root.findall(tag):
                fr = anc.find(f"{{{NS_XDR}}}from")
                if fr is None:
                    continue
                r_el = fr.find(f"{{{NS_XDR}}}row")
                c_el = fr.find(f"{{{NS_XDR}}}col")
                if r_el is not None and c_el is not None:
                    drawing_anchors.append((int(r_el.text) + 1, int(c_el.text) + 1))

    has_cellimages = any("cellimages.xml" in n.lower() for n in z.namelist())
    cellimage_count = 0
    if has_cellimages:
        for n in z.namelist():
            if n.lower().endswith("cellimages.xml"):
                croot = ET.fromstring(z.read(n))
                cellimage_count += sum(1 for e in croot.iter() if e.tag.endswith("cellImage"))

    return {
        "total_drawing": len(drawing_anchors),
        "core_drawing": sum(1 for _, c in drawing_anchors if c <= max_core_col),
        "dropped_right_drawing": sum(1 for _, c in drawing_anchors if c > max_core_col),
        "has_cellimages": has_cellimages,
        "cellimage_count": cellimage_count,
    }


def write_filtered_xlsx(
    src_path: Path,
    dst_path: Path,
    sheet_path: str,
    drawing_files: List[str],
    struct: dict,
    keep_product_rows: List[int],
    mappings: List[Tuple[str, str]],
    desens_cfg: dict,
    hit_counter: Dict[str, int],
    vault: Optional[ReversibleVault] = None,
) -> dict:
    data_start = struct["data_start"]
    max_core_col = struct["max_core_col"]
    footer_rows = struct["footer_rows"]
    orig_last_prod = struct["product_rows"][-1] if struct["product_rows"] else data_start

    old_to_new: Dict[int, int] = {r: r for r in range(1, data_start)}
    cur_r = data_start
    for pr in keep_product_rows:
        old_to_new[pr] = cur_r
        cur_r += 1
    new_last_prod = cur_r - 1 if keep_product_rows else data_start
    for fr in footer_rows:
        old_to_new[fr] = cur_r
        cur_r += 1
    new_max_row = max(old_to_new.values()) if old_to_new else data_start

    stats = {"kept_rows": len(keep_product_rows), "expected_drawings": 0, "actual_drawings": 0, "dispimg_refs": 0}

    with zipfile.ZipFile(src_path, "r") as zin:
        sst_orig = load_shared_strings(zin)
        sheet_root = ET.fromstring(zin.read(sheet_path))
        expand_shared_formulas(sheet_root)
        mask_remark_cells_in_sheet(sheet_root, sst_orig, desens_cfg, hit_counter, vault=vault)

        dim = sheet_root.find(f"{{{NS_MAIN}}}dimension")
        if dim is not None:
            dim.set("ref", f"A1:{idx_to_col(max_core_col)}{new_max_row}")

        cols_elem = sheet_root.find(f"{{{NS_MAIN}}}cols")
        if cols_elem is not None:
            for col in list(cols_elem):
                cmin = int(col.attrib.get("min", "1"))
                cmax = int(col.attrib.get("max", "1"))
                if cmin > max_core_col:
                    cols_elem.remove(col)
                elif cmax > max_core_col:
                    col.set("max", str(max_core_col))

        sheet_data = sheet_root.find(f"{{{NS_MAIN}}}sheetData")
        dispimg_ids: Set[str] = set()
        keep_set = set(keep_product_rows)
        footer_set = set(footer_rows)

        for row in list(sheet_data):
            old_r = int(row.attrib["r"])
            if old_r not in old_to_new:
                sheet_data.remove(row)
                continue
            new_r = old_to_new[old_r]
            row.set("r", str(new_r))
            row.attrib.pop("spans", None)
            is_prod = old_r in keep_set
            is_footer = old_r in footer_set

            for c in list(row):
                c_idx, _ = parse_cell_ref(c.attrib["r"])
                if c_idx > max_core_col:
                    row.remove(c)
                    continue
                c.set("r", f"{idx_to_col(c_idx)}{new_r}")

                if c.attrib.get("t") == "inlineStr":
                    for t_el in c.iter(f"{{{NS_MAIN}}}t"):
                        if t_el.text:
                            t_el.text = apply_replacements(t_el.text, mappings, desens_cfg, hit_counter, vault=vault)

                if c.attrib.get("t", "") in ("", "n") and c.find(f"{{{NS_MAIN}}}f") is None:
                    v_el = c.find(f"{{{NS_MAIN}}}v")
                    if v_el is not None and v_el.text:
                        vtxt = v_el.text.strip()
                        new_vtxt = apply_replacements(vtxt, mappings, desens_cfg, hit_counter, vault=vault)
                        if new_vtxt != vtxt:
                            c.set("t", "inlineStr")
                            c.remove(v_el)
                            is_el = ET.SubElement(c, f"{{{NS_MAIN}}}is")
                            t_el = ET.SubElement(is_el, f"{{{NS_MAIN}}}t")
                            t_el.text = new_vtxt

                f_el = c.find(f"{{{NS_MAIN}}}f")
                if f_el is not None and f_el.text:
                    ftxt = f_el.text.strip()
                    m_disp = re.search(r'DISPIMG\("([^"]+)"', ftxt, re.IGNORECASE)
                    if m_disp:
                        dispimg_ids.add(m_disp.group(1))
                    if is_prod:
                        new_ftxt = rewrite_row_formula(ftxt, old_r, new_r)
                        if new_ftxt != ftxt:
                            f_el.text = new_ftxt
                    elif is_footer:
                        new_ftxt = rewrite_footer_sum_formula(ftxt, data_start, orig_last_prod, new_last_prod)
                        if new_ftxt != ftxt:
                            f_el.text = new_ftxt
                            v_el = c.find(f"{{{NS_MAIN}}}v")
                            if v_el is not None:
                                c.remove(v_el)

        stats["dispimg_refs"] = len(dispimg_ids)

        merges_elem = sheet_root.find(f"{{{NS_MAIN}}}mergeCells")
        if merges_elem is not None:
            new_merges = []
            for mc in list(merges_elem):
                c1, r1, c2, r2 = parse_range_ref(mc.attrib["ref"])
                if c1 > max_core_col:
                    continue
                if c2 > max_core_col:
                    if r1 < struct["header_row"]:
                        c2 = max_core_col
                    else:
                        continue
                if all(rr in old_to_new for rr in range(r1, r2 + 1)):
                    nr1, nr2 = old_to_new[r1], old_to_new[r2]
                    if nr2 - nr1 == r2 - r1:
                        mc.set("ref", f"{idx_to_col(c1)}{nr1}:{idx_to_col(c2)}{nr2}")
                        new_merges.append(mc)
            for mc in list(merges_elem):
                merges_elem.remove(mc)
            if new_merges:
                merges_elem.set("count", str(len(new_merges)))
                for mc in new_merges:
                    merges_elem.append(mc)
            else:
                sheet_root.remove(merges_elem)

        for cf in list(sheet_root.findall(f"{{{NS_MAIN}}}conditionalFormatting")):
            sheet_root.remove(cf)

        new_row_y_emus = compute_row_y_emus(sheet_root, new_max_row)
        drawing_bytes_map: Dict[str, bytes] = {}
        drawing_rels_bytes_map: Dict[str, bytes] = {}
        kept_media_targets: Set[str] = set()

        other_drawings = [n for n in zin.namelist() if re.match(r"xl/drawings/drawing\d+\.xml$", n) and n not in drawing_files]
        for odf in other_drawings:
            orels = odf.replace("xl/drawings/", "xl/drawings/_rels/") + ".rels"
            if orels in zin.namelist():
                for rel in ET.fromstring(zin.read(orels)):
                    tgt = rel.attrib.get("Target", "")
                    if tgt:
                        kept_media_targets.add(os.path.normpath(os.path.join("xl/drawings", tgt)).replace("\\", "/"))

        for df in drawing_files:
            droot = ET.fromstring(zin.read(df))
            kept_rids: Set[str] = set()
            for anc in list(droot):
                if anc.tag not in (f"{{{NS_XDR}}}twoCellAnchor", f"{{{NS_XDR}}}oneCellAnchor"):
                    continue
                fr = anc.find(f"{{{NS_XDR}}}from")
                if fr is None:
                    droot.remove(anc)
                    continue
                r_el = fr.find(f"{{{NS_XDR}}}row")
                c_el = fr.find(f"{{{NS_XDR}}}col")
                if r_el is None or c_el is None:
                    droot.remove(anc)
                    continue
                old_r = int(r_el.text) + 1
                old_c = int(c_el.text) + 1
                if old_c > max_core_col or old_r not in old_to_new:
                    droot.remove(anc)
                    continue

                stats["expected_drawings"] += 1
                new_r_1based = old_to_new[old_r]
                delta = new_r_1based - old_r
                r_el.text = str(int(r_el.text) + delta)
                to_el = anc.find(f"{{{NS_XDR}}}to")
                if to_el is not None:
                    to_r = to_el.find(f"{{{NS_XDR}}}row")
                    if to_r is not None:
                        to_r.text = str(max(int(r_el.text), int(to_r.text) + delta))
                row_off_el = fr.find(f"{{{NS_XDR}}}rowOff")
                row_off = int(row_off_el.text) if (row_off_el is not None and row_off_el.text) else 0
                new_abs_y = new_row_y_emus.get(new_r_1based, 0) + row_off
                for off_el in anc.iter(f"{{{NS_A}}}off"):
                    if "y" in off_el.attrib:
                        off_el.set("y", str(new_abs_y))

                stats["actual_drawings"] += 1
                for blip in anc.iter(f"{{{NS_A}}}blip"):
                    rid = blip.attrib.get(f"{{{NS_REL}}}embed")
                    if rid:
                        kept_rids.add(rid)

            drawing_bytes_map[df] = serialize_clean_xml(droot)

            rels_path = df.replace("xl/drawings/", "xl/drawings/_rels/") + ".rels"
            if rels_path in zin.namelist():
                rroot = ET.fromstring(zin.read(rels_path))
                for rel in list(rroot):
                    rid = rel.attrib.get("Id", "")
                    target = rel.attrib.get("Target", "")
                    if rid in kept_rids:
                        kept_media_targets.add(os.path.normpath(os.path.join("xl/drawings", target)).replace("\\", "/"))
                    else:
                        rroot.remove(rel)
                drawing_rels_bytes_map[rels_path] = serialize_clean_xml(rroot, default_ns=NS_PKG_REL)

        has_cellimages = any("cellimages.xml" in n.lower() for n in zin.namelist())
        if has_cellimages:
            for n in zin.namelist():
                if n.startswith("xl/media/"):
                    kept_media_targets.add(n)

        dst_path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(dst_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                name = item.filename
                if name == "xl/calcChain.xml":
                    continue
                if name.startswith("xl/media/") and drawing_files and not has_cellimages and name not in kept_media_targets:
                    continue

                if name == sheet_path:
                    data = serialize_clean_xml(sheet_root)
                elif re.match(r"xl/worksheets/sheet\d+\.xml$", name):
                    other_root = ET.fromstring(zin.read(name))
                    mask_remark_cells_in_sheet(other_root, sst_orig, desens_cfg, hit_counter, vault=vault)
                    for c_el in other_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row/{{{NS_MAIN}}}c"):
                        if c_el.attrib.get("t") == "inlineStr":
                            for t_el in c_el.iter(f"{{{NS_MAIN}}}t"):
                                if t_el.text:
                                    t_el.text = apply_replacements(t_el.text, mappings, desens_cfg, hit_counter, vault=vault)
                        elif c_el.attrib.get("t", "") in ("", "n") and c_el.find(f"{{{NS_MAIN}}}f") is None:
                            v_el = c_el.find(f"{{{NS_MAIN}}}v")
                            if v_el is not None and v_el.text:
                                vtxt = v_el.text.strip()
                                new_vtxt = apply_replacements(vtxt, mappings, desens_cfg, hit_counter, vault=vault)
                                if new_vtxt != vtxt:
                                    c_el.set("t", "inlineStr")
                                    c_el.remove(v_el)
                                    is_el = ET.SubElement(c_el, f"{{{NS_MAIN}}}is")
                                    t_el = ET.SubElement(is_el, f"{{{NS_MAIN}}}t")
                                    t_el.text = new_vtxt
                    data = serialize_clean_xml(other_root)
                elif name in drawing_bytes_map:
                    data = drawing_bytes_map[name]
                elif name in drawing_rels_bytes_map:
                    data = drawing_rels_bytes_map[name]
                elif name == "xl/sharedStrings.xml":
                    data = desensitize_shared_strings(zin.read(name), mappings, desens_cfg, hit_counter, vault=vault)
                elif name == "docProps/core.xml":
                    data = desensitize_core_props(zin.read(name), mappings, desens_cfg, hit_counter, vault=vault)
                elif "comments" in name.lower() and name.endswith(".xml"):
                    c_txt = zin.read(name).decode("utf-8", errors="ignore")
                    data = apply_replacements(c_txt, mappings, desens_cfg, hit_counter, vault=vault).encode("utf-8")
                elif name == "xl/workbook.xml":
                    wroot = ET.fromstring(zin.read(name))
                    cpr = wroot.find(f"{{{NS_MAIN}}}calcPr")
                    if cpr is None:
                        cpr = ET.SubElement(wroot, f"{{{NS_MAIN}}}calcPr")
                    cpr.set("fullCalcOnLoad", "1")
                    data = serialize_clean_xml(wroot)
                elif name == "[Content_Types].xml":
                    ctroot = ET.fromstring(zin.read(name))
                    for ov in list(ctroot):
                        if ov.attrib.get("PartName") == "/xl/calcChain.xml":
                            ctroot.remove(ov)
                    data = serialize_clean_xml(ctroot, default_ns=NS_CT)
                elif name == "xl/_rels/workbook.xml.rels":
                    wrel = ET.fromstring(zin.read(name))
                    for rel in list(wrel):
                        if "calcChain" in rel.attrib.get("Target", ""):
                            wrel.remove(rel)
                    data = serialize_clean_xml(wrel, default_ns=NS_PKG_REL)
                else:
                    data = zin.read(name)

                zout.writestr(name, data)

    return stats


def scan_unmapped_risks(struct: dict, out_name: str, mappings: List[Tuple[str, str]], desens_cfg: dict) -> List[str]:
    warnings = []
    mapped_dsts = {dst for _, dst in mappings}
    risk_kws = desens_cfg.get("header_risk_keywords", [])
    for r in range(1, struct["header_row"]):
        vals = struct["rows_map"].get(r, {})
        line = " ".join(vals.values()).strip()
        if any(k in line for k in risk_kws):
            m = re.search(r"[：:]\s*(.+)", line)
            if m:
                val = m.group(1).strip()
                if val and not any(dst in val for dst in mapped_dsts):
                    warnings.append(f"第 {r} 行抬头含未映射文本：「{val[:40]}」，请人工确认是否需补入《脱敏映射表》")
    if re.search(r"[A-Za-z]{4,}\s+[A-Za-z]{4,}", out_name):
        warnings.append(f"输出文件名「{out_name}」仍含英文短语，请人工确认是否含客户或项目全称")
    return warnings


def make_mapping_template(target_path: Path) -> None:
    """生成企业通用 3-Sheet 空白《脱敏映射表_模板.xlsx》。"""
    def _sheet_xml(rows: List[Tuple[str, str, str]]) -> bytes:
        body = []
        for r_idx, (a, b, c) in enumerate(rows, 1):
            cells = []
            for col_l, val in (("A", a), ("B", b), ("C", c)):
                esc = val.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                cells.append(f'<c r="{col_l}{r_idx}" t="inlineStr"><is><t>{esc}</t></is></c>')
            body.append(f'<row r="{r_idx}">{"".join(cells)}</row>')
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<cols><col min="1" max="1" width="34" customWidth="1"/>'
            '<col min="2" max="2" width="18" customWidth="1"/>'
            '<col min="3" max="3" width="34" customWidth="1"/></cols>'
            f'<sheetData>{"".join(body)}</sheetData></worksheet>'
        ).encode("utf-8")

    s1 = _sheet_xml([
        ("原名称", "脱敏代号", "备注（仅留本机/内网，严禁上传公网AI）"),
        ("示例经销商全称A", "JXS-HD01", "A列填经销商/客户/门店全称，B列填代号"),
        ("Sample Overseas Buyer", "KH-HW01", "海外客户英文全称同样自动替换"),
    ])
    s2 = _sheet_xml([
        ("原名称", "脱敏代号", "备注（仅留本机/内网，严禁上传公网AI）"),
        ("示例钣金外协供应商A", "GYS-BJ01", "A列填供应商/外协厂全称，B列填代号"),
        ("示例电器配件供应商B", "GYS-DQ01", "新增供应商随时往下加行即可"),
    ])
    s3 = _sheet_xml([
        ("原名称", "脱敏代号", "备注（仅留本机/内网，严禁上传公网AI）"),
        ("示例核算主体公司A", "ZT-A", "A列填集团主体/子公司/开户行全称，B列填代号"),
        ("示例开户银行支行名称", "YH-01", "银行账号/税号/身份证号已由正则自动打码"),
    ])
    ct = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>'
    ).encode("utf-8")
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    ).encode("utf-8")
    wb = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets>'
        '<sheet name="客户与经销商映射" sheetId="1" r:id="rId1"/>'
        '<sheet name="供应商与外协映射" sheetId="2" r:id="rId2"/>'
        '<sheet name="银行账户与主体映射" sheetId="3" r:id="rId3"/>'
        '</sheets></workbook>'
    ).encode("utf-8")
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>'
        '</Relationships>'
    ).encode("utf-8")

    target_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(target_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", wb)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/worksheets/sheet1.xml", s1)
        z.writestr("xl/worksheets/sheet2.xml", s2)
        z.writestr("xl/worksheets/sheet3.xml", s3)


def process_workbook(
    src_path: Path,
    cfg: dict,
    map_path: Optional[Path],
    out_dir: Path,
    sheet_index: int = 1,
    manual_max_col: Optional[int] = None,
    manual_split_col: Optional[str] = None,
    no_split: bool = False,
    vault_path: Optional[Path] = None,
) -> Path:
    mappings = load_mapping_file(map_path)
    desens_cfg = cfg["desensitize"]
    hit_counter: Dict[str, int] = {}

    vault: Optional[ReversibleVault] = None
    if desens_cfg.get("reversible_tokens", False):
        if vault_path is None:
            base = map_path.parent if map_path else Path(__file__).resolve().parent.parent
            vault_path = base / "本地还原密钥库_绝不上传.json"
        vault = ReversibleVault(vault_path)

    mappings, auto_new_rows, auto_write_warn = auto_discover_and_append_mappings(
        src_path, map_path, mappings, desens_cfg
    )
    if auto_new_rows:
        print(f"  [自动识别新客户] 新增 {len(auto_new_rows)} 条客户/个人映射并已同步应用")
    if auto_write_warn:
        print(f"  [提示] {auto_write_warn}")

    with zipfile.ZipFile(src_path, "r") as z:
        sheet_path, drawing_files = resolve_sheet_and_drawings(z, sheet_index)
        sst = load_shared_strings(z)
        sheet_root = ET.fromstring(z.read(sheet_path))
        struct = detect_table_structure(
            sheet_root, sst, cfg, manual_max_col=manual_max_col, manual_split_col=manual_split_col
        )
        img_info = inspect_images_in_zip(z, drawing_files, struct["max_core_col"])

    clean_stem = apply_replacements(src_path.stem.strip(), mappings, desens_cfg, hit_counter, vault=vault)
    clean_stem = re.sub(r"[\\/:*?\"<>|]", "_", clean_stem)
    out_dir.mkdir(parents=True, exist_ok=True)

    master_out = out_dir / f"00_{clean_stem}_已脱敏清脏列.xlsx"
    master_stats = write_filtered_xlsx(
        src_path, master_out, sheet_path, drawing_files, struct, struct["product_rows"], mappings, desens_cfg, hit_counter, vault=vault
    )

    do_split = bool(cfg.get("split_enabled", False)) and (not no_split) and (struct["split_col"] is not None)
    split_reports = []
    multi_notes: List[str] = []

    if do_split:
        split_dir = out_dir / "拆分结果"
        split_dir.mkdir(parents=True, exist_ok=True)
        cat_rows: Dict[str, List[int]] = {}
        for pr in struct["product_rows"]:
            split_txt = struct["rows_map"].get(pr, {}).get(struct["split_col"], "")
            seq_txt = struct["rows_map"].get(pr, {}).get(struct["seq_col"], str(pr))
            cats = classify_row(split_txt, cfg)
            if len(cats) > 1:
                clean_val = re.sub(r"\s+", " ", split_txt).strip()
                multi_notes.append(f"序号 {seq_txt}（原第 {pr} 行）「{clean_val[:36]}」→ 同时拆入：{', '.join(cats)}")
            for c in cats:
                cat_rows.setdefault(c, []).append(pr)

        for cat_name in sorted(cat_rows.keys()):
            sub_out = split_dir / f"{cat_name}_{clean_stem}.xlsx"
            st = write_filtered_xlsx(
                src_path, sub_out, sheet_path, drawing_files, struct, cat_rows[cat_name], mappings, desens_cfg, hit_counter, vault=vault
            )
            split_reports.append((cat_name, sub_out.name, st))

    vault_warn = vault.save() if vault is not None else None
    if vault_warn:
        print(f"  [提示] {vault_warn}")

    risk_warnings = scan_unmapped_risks(struct, clean_stem, mappings, desens_cfg)
    lines = [
        "========================================================",
        "企业通用 · 表格本地脱敏与保图拆表校验报告",
        "========================================================",
        f"使用配置：{cfg.get('preset_name', '自定义配置')}（split_enabled={do_split}, split_mode={cfg.get('split_mode')}）",
        f"原始文件：{src_path.name}（工作表 sheet{sheet_index}）",
        f"映射表：{map_path.name if map_path and map_path.exists() else '（未提供）'}（共加载 {len(mappings)} 条映射规则）",
        f"结构识别：表头第 {struct['header_row']} 行 | 数据起始第 {struct['data_start']} 行 | 核心列截止第 {struct['max_core_col']} 列（{idx_to_col(struct['max_core_col'])}列）",
        f"有效数据行：{len(struct['product_rows'])} 行 | 表尾保留行：{len(struct['footer_rows'])} 行",
        "",
        "【一、图片探测与保图验收】",
        f"- 随单元格浮动图（xl/drawings/drawing*.xml）：原表共 {img_info['total_drawing']} 张（核心列内 {img_info['core_drawing']} 张，右侧裁除区 {img_info['dropped_right_drawing']} 张）",
        f"- WPS 单元格嵌图（xl/cellimages.xml / DISPIMG）：{'检测到 ' + str(img_info['cellimage_count']) + ' 张（已整包保留）' if img_info['has_cellimages'] else '0 张'}",
        f"- 脱敏总表《{master_out.name}》：{master_stats['kept_rows']} 行 | 浮动图 应留 {master_stats['expected_drawings']} / 实留 {master_stats['actual_drawings']} {'[通过]' if master_stats['expected_drawings'] == master_stats['actual_drawings'] else '[异常]'} | DISPIMG {master_stats['dispimg_refs']} 处",
    ]

    if do_split:
        lines += ["", "【二、拆表结果明细】"]
        for cat_name, fname, st in split_reports:
            ok = "[通过]" if st["expected_drawings"] == st["actual_drawings"] else "[异常]"
            lines.append(
                f"- {cat_name}（{fname}）：{st['kept_rows']} 行 | 浮动图 应留 {st['expected_drawings']} / 实留 {st['actual_drawings']} {ok} | DISPIMG {st['dispimg_refs']} 处"
            )
        if cfg.get("split_mode") == "keyword_multi":
            lines += ["", f"【三、多标签跨表归类复核提醒（共 {len(multi_notes)} 行）】"]
            lines.extend(f"- {x}" for x in multi_notes) if multi_notes else lines.append("- 无跨表重复项")
    else:
        lines += ["", "【二、拆表状态】", "- 本次按配置仅执行脱敏与清脏列（未拆分子表）"]

    lines += ["", "【脱敏替换记录与高风险人工复核提醒】"]
    if auto_new_rows:
        lines.append(f"- [自动新增映射] 本次自动识别并顺延编号 {len(auto_new_rows)} 条新客户/个人（已写回映射表）")
    if auto_write_warn:
        lines.append(f"- ⚠ 映射表写回提示：{auto_write_warn}")
    if vault is not None:
        lines.append(f"- [可逆还原密钥] 已启用可逆代号模式，密钥仅留本机：{vault.vault_path.name}（绝不上传 AI）")
    if vault_warn:
        lines.append(f"- ⚠ 可逆密钥保存提示：{vault_warn}")
    if hit_counter:
        lines.extend(f"- 已替换：{k}（共 {v} 处）" for k, v in sorted(hit_counter.items(), key=lambda kv: -kv[1]))
    else:
        lines.append("- 本次未命中任何映射或正则脱敏词条")
    if risk_warnings:
        lines.append("")
        lines.append("⚠ 高风险人工复核提醒（发给公网 AI 前请先快扫一眼）：")
        lines.extend(f"  * {w}" for w in risk_warnings)
    else:
        lines.append("- 抬头与文件名未发现明显漏替换风险（仍建议发 AI 前人工快扫一遍备注列）")

    report_path = out_dir / "校验报告.txt"
    report_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return report_path


# ==========================================================================
# 反向还原引擎（将脱敏后的表格/文档里的代号一键还原为真实名称与信息）
# ==========================================================================

_SUSPECT_CODE_RE = re.compile(
    r"(?<![A-Za-z0-9])(?:(?:KH|GR|GYS|JXS|ZT|YH|FP|TAX|BANK|TEL|MAIL|ID|BZ|HC)-?\d+[A-Za-z0-9]*|主体[A-Z])(?![A-Za-z0-9])"
)
_LEGACY_MASK_RE = re.compile(
    r"(?:\d{3,4}\*{4,12}[\dXx]{3,4}|TAX-\*{4}[A-Z0-9]{2}|EMAIL-\*{4}|\[备注已脱敏\]|\[红冲说明已脱敏\])"
)
_FORMULA_STR_LITERAL_RE = re.compile(r'"((?:[^"]|"")*)"')


def build_reverse_mapping(
    map_path: Optional[Path],
    vault_path: Optional[Path] = None,
) -> Tuple[Dict[str, str], Dict[str, List[str]]]:
    """构建「代号 -> 真实名称/信息」反向字典。
    - 映射表中多个原名指向同一代号（如全称与简称、带（个人）与不带）时，自动优先选用最长正式全称，
      并记录到 alias_conflicts 供校验报告提示。
    - 合并本地可逆密钥库中的号码/备注代号（同时支持 [备注:BZ-0001] 与裸 BZ-0001）。
    """
    candidates: Dict[str, List[str]] = {}

    if map_path and map_path.exists():
        skip_headers = {"客户全称", "供应商全称", "原名称", "敏感名称", "原实体名称", "主体/银行全称", "经销商全称"}
        ordered_rows: List[Tuple[str, str]] = []
        if map_path.suffix.lower() == ".csv":
            with map_path.open("r", encoding="utf-8-sig", newline="") as f:
                for row in csv.reader(f):
                    if len(row) >= 2:
                        src, dst = row[0].strip(), row[1].strip()
                        if src and dst and src not in skip_headers:
                            ordered_rows.append((src, dst))
        elif map_path.suffix.lower() == ".xlsx":
            with zipfile.ZipFile(map_path, "r") as z:
                sst = load_shared_strings(z)
                sheet_files = sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
                for sf in sheet_files:
                    sroot = ET.fromstring(z.read(sf))
                    for row in sroot.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
                        rnum = int(row.attrib.get("r", "0"))
                        if rnum <= 1:
                            continue
                        row_vals: Dict[int, str] = {}
                        for c in row.findall(f"{{{NS_MAIN}}}c"):
                            cidx, _ = parse_cell_ref(c.attrib["r"])
                            row_vals[cidx] = get_cell_text(c, sst).strip()
                        src, dst = row_vals.get(1, ""), row_vals.get(2, "")
                        if src and dst and src not in skip_headers:
                            ordered_rows.append((src, dst))
        for src, dst in ordered_rows:
            lst = candidates.setdefault(dst, [])
            if src not in lst:
                lst.append(src)

    rev_map: Dict[str, str] = {}
    alias_conflicts: Dict[str, List[str]] = {}
    for code, names in candidates.items():
        # 按字符长度降序，同长度保持映射表原行序，确保全称优先于简称
        chosen = max(names, key=lambda s: len(s))
        rev_map[code] = chosen
        if len(names) > 1:
            alias_conflicts[code] = names

    if vault_path is None:
        base = map_path.parent if map_path else Path(__file__).resolve().parent.parent
        vault_path = base / "本地还原密钥库_绝不上传.json"
    if vault_path and vault_path.exists():
        vault = ReversibleVault(vault_path)
        for tok, orig in vault.token_to_val.items():
            rev_map[tok] = orig
            if tok.startswith("BZ-"):
                rev_map[f"[备注:{tok}]"] = orig
            elif tok.startswith("HC-"):
                rev_map[f"[红冲备注:{tok}]"] = orig

    return rev_map, alias_conflicts


def compile_restore_regex(rev_map: Dict[str, str]) -> Optional[re.Pattern]:
    """将全部代号编译为单遍边界保护正则（长代号优先），避免二次扫描破坏已还原真名，
    并防止 KH-1 误匹配 KH-10 / KH-100。
    """
    if not rev_map:
        return None
    parts: List[str] = []
    for code in sorted(rev_map.keys(), key=len, reverse=True):
        if not code:
            continue
        esc = re.escape(code)
        prefix_guard = r"(?<![A-Za-z0-9])" if re.match(r"^[A-Za-z0-9]", code) else ""
        suffix_guard = r"(?![A-Za-z0-9])" if re.search(r"[A-Za-z0-9]$", code) else ""
        parts.append(f"{prefix_guard}{esc}{suffix_guard}")
    if not parts:
        return None
    return re.compile("|".join(parts))


def apply_restore_text(
    text: str,
    pattern: Optional[re.Pattern],
    rev_map: Dict[str, str],
    hit_counter: Dict[str, int],
) -> str:
    if not text or pattern is None:
        return text

    def _repl(m: re.Match) -> str:
        code = m.group(0)
        orig = rev_map[code]
        hit_counter[f"{code} -> {orig}"] = hit_counter.get(f"{code} -> {orig}", 0) + 1
        return orig

    return pattern.sub(_repl, text)


def restore_formula_string_literals(
    formula: str,
    pattern: Optional[re.Pattern],
    rev_map: Dict[str, str],
    hit_counter: Dict[str, int],
) -> str:
    """仅替换 Excel 公式中双引号字符串字面量内的代号（如 SUMIF(B:B,"KH-001",E:E)），不碰单元格地址与函数名。"""
    if not formula or pattern is None or '"' not in formula:
        return formula

    def _lit_repl(m: re.Match) -> str:
        inner = m.group(1).replace('""', '"')
        restored = apply_restore_text(inner, pattern, rev_map, hit_counter)
        if restored == inner:
            return m.group(0)
        return '"' + restored.replace('"', '""') + '"'

    return _FORMULA_STR_LITERAL_RE.sub(_lit_repl, formula)


def _sanitize_excel_sheet_name(name: str) -> str:
    cleaned = re.sub(r"[:\\/?*\[\]]", "_", name).strip("'")
    return cleaned[:31] if len(cleaned) > 31 else cleaned


def _collect_residual_findings(
    text: str,
    suspect_hits: Dict[str, int],
    legacy_mask_hits: Dict[str, int],
) -> None:
    if not text:
        return
    for m in _SUSPECT_CODE_RE.finditer(text):
        tok = m.group(0)
        suspect_hits[tok] = suspect_hits.get(tok, 0) + 1
    for m in _LEGACY_MASK_RE.finditer(text):
        tok = m.group(0)
        legacy_mask_hits[tok] = legacy_mask_hits.get(tok, 0) + 1


def _build_restored_stem(src_stem: str, pattern: Optional[re.Pattern], rev_map: Dict[str, str], hit_counter: Dict[str, int]) -> str:
    stem = src_stem.strip()
    stem = re.sub(r"^00_", "", stem)
    stem = re.sub(r"_已脱敏清脏列$", "", stem)
    stem = re.sub(r"_已脱敏$", "", stem)
    stem = apply_restore_text(stem, pattern, rev_map, hit_counter)
    stem = re.sub(r"[\\/:*?\"<>|]", "_", stem).strip()
    return stem or "表格"


def restore_workbook(
    src_path: Path,
    out_dir: Path,
    map_path: Optional[Path],
    vault_path: Optional[Path] = None,
) -> Tuple[Path, Path]:
    """无损还原 .xlsx 表格中的脱敏代号，保留全部工作表、样式、公式、合并单元格与图片。
    返回 (还原后xlsx路径, 还原校验报告路径)。
    """
    rev_map, alias_conflicts = build_reverse_mapping(map_path, vault_path=vault_path)
    pattern = compile_restore_regex(rev_map)
    hit_counter: Dict[str, int] = {}
    suspect_hits: Dict[str, int] = {}
    legacy_mask_hits: Dict[str, int] = {}
    formula_updated_cnt = 0
    sheet_renames: Dict[str, str] = {}

    restored_stem = _build_restored_stem(src_path.stem, pattern, rev_map, hit_counter)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_xlsx = out_dir / f"{restored_stem}_已还原.xlsx"

    with zipfile.ZipFile(src_path, "r") as zin:
        # 预先检查工作表名称是否含代号
        if "xl/workbook.xml" in zin.namelist() and pattern is not None:
            wb_probe = ET.fromstring(zin.read("xl/workbook.xml"))
            used_names: Set[str] = set()
            for sh in wb_probe.findall(f".//{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet"):
                old_name = sh.attrib.get("name", "")
                new_name = apply_restore_text(old_name, pattern, rev_map, hit_counter)
                if new_name != old_name:
                    safe_name = _sanitize_excel_sheet_name(new_name)
                    if safe_name and safe_name not in used_names:
                        sheet_renames[old_name] = safe_name
                        used_names.add(safe_name)
                    else:
                        used_names.add(old_name)
                else:
                    used_names.add(old_name)

        # 第一遍写回全部归档成员（完全保留原表布局、列宽、行高、样式、图片与公式）
        out_members: Dict[str, bytes] = {}
        for item in zin.infolist():
            name = item.filename
            raw = zin.read(name)

            if name == "xl/sharedStrings.xml":
                sroot = ET.fromstring(raw)
                for si in sroot.findall(f"{{{NS_MAIN}}}si"):
                    t_nodes = list(si.iter(f"{{{NS_MAIN}}}t"))
                    full_text = "".join(t.text or "" for t in t_nodes)
                    if not full_text:
                        continue
                    # 优先逐节点替换以保留富文本格式
                    node_changed = False
                    for t_el in t_nodes:
                        if t_el.text:
                            nt = apply_restore_text(t_el.text, pattern, rev_map, hit_counter)
                            if nt != t_el.text:
                                t_el.text = nt
                                if nt.startswith(" ") or nt.endswith(" ") or "\n" in nt:
                                    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                                node_changed = True
                    # 若代号被拆在多个富文本 <r> 节点之间，整段合并还原
                    joined_after = "".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t"))
                    final_text = apply_restore_text(joined_after, pattern, rev_map, hit_counter)
                    if final_text != joined_after:
                        for child in list(si):
                            si.remove(child)
                        t_new = ET.SubElement(si, f"{{{NS_MAIN}}}t")
                        if final_text.startswith(" ") or final_text.endswith(" ") or "\n" in final_text:
                            t_new.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        t_new.text = final_text
                        joined_after = final_text
                    _collect_residual_findings(joined_after, suspect_hits, legacy_mask_hits)
                out_members[name] = serialize_clean_xml(sroot)

            elif re.match(r"xl/worksheets/sheet\d+\.xml$", name):
                sh_root = ET.fromstring(raw)
                for c_el in sh_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row/{{{NS_MAIN}}}c"):
                    ctype = c_el.attrib.get("t", "")
                    if ctype == "inlineStr":
                        t_nodes = list(c_el.iter(f"{{{NS_MAIN}}}t"))
                        for t_el in t_nodes:
                            if t_el.text:
                                nt = apply_restore_text(t_el.text, pattern, rev_map, hit_counter)
                                if nt != t_el.text:
                                    t_el.text = nt
                                    if nt.startswith(" ") or nt.endswith(" ") or "\n" in nt:
                                        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        joined = "".join(t.text or "" for t in c_el.iter(f"{{{NS_MAIN}}}t"))
                        final_txt = apply_restore_text(joined, pattern, rev_map, hit_counter)
                        if final_txt != joined:
                            is_el = c_el.find(f"{{{NS_MAIN}}}is")
                            if is_el is not None:
                                for ch in list(is_el):
                                    is_el.remove(ch)
                                t_new = ET.SubElement(is_el, f"{{{NS_MAIN}}}t")
                                if final_txt.startswith(" ") or final_txt.endswith(" ") or "\n" in final_txt:
                                    t_new.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                                t_new.text = final_txt
                            joined = final_txt
                        _collect_residual_findings(joined, suspect_hits, legacy_mask_hits)
                    elif ctype == "str":
                        v_el = c_el.find(f"{{{NS_MAIN}}}v")
                        if v_el is not None and v_el.text:
                            nt = apply_restore_text(v_el.text, pattern, rev_map, hit_counter)
                            if nt != v_el.text:
                                v_el.text = nt
                            _collect_residual_findings(v_el.text, suspect_hits, legacy_mask_hits)

                    f_el = c_el.find(f"{{{NS_MAIN}}}f")
                    if f_el is not None and f_el.text:
                        orig_f = f_el.text
                        new_f = restore_formula_string_literals(orig_f, pattern, rev_map, hit_counter)
                        for old_sn, new_sn in sheet_renames.items():
                            new_f = new_f.replace(f"'{old_sn}'!", f"'{new_sn}'!")
                            if re.fullmatch(r"[\w\u4e00-\u9fff]+", old_sn):
                                new_f = re.sub(rf"(?<![A-Za-z0-9_\u4e00-\u9fff]){re.escape(old_sn)}!", f"'{new_sn}'!", new_f)
                        if new_f != orig_f:
                            f_el.text = new_f
                            formula_updated_cnt += 1
                            v_el = c_el.find(f"{{{NS_MAIN}}}v")
                            if v_el is not None:
                                c_el.remove(v_el)
                out_members[name] = serialize_clean_xml(sh_root)

            elif ("comments" in name.lower()) and name.endswith(".xml"):
                try:
                    croot = ET.fromstring(raw)
                    for t_el in croot.iter():
                        if t_el.tag.split("}")[-1] == "t" and t_el.text:
                            nt = apply_restore_text(t_el.text, pattern, rev_map, hit_counter)
                            if nt != t_el.text:
                                t_el.text = nt
                            _collect_residual_findings(t_el.text, suspect_hits, legacy_mask_hits)
                    out_members[name] = serialize_clean_xml(croot)
                except Exception:
                    out_members[name] = raw

            elif name == "docProps/core.xml":
                try:
                    proot = ET.fromstring(raw)
                    for el in proot.iter():
                        if el.text and el.text.strip():
                            if el.text.strip() == "DESENSITIZED":
                                el.text = ""
                            else:
                                el.text = apply_restore_text(el.text, pattern, rev_map, hit_counter)
                    out_members[name] = serialize_clean_xml(proot)
                except Exception:
                    out_members[name] = raw

            elif name == "xl/workbook.xml":
                wroot = ET.fromstring(raw)
                if sheet_renames:
                    for sh in wroot.findall(f".//{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet"):
                        old_name = sh.attrib.get("name", "")
                        if old_name in sheet_renames:
                            sh.set("name", sheet_renames[old_name])
                out_members[name] = serialize_clean_xml(wroot)

            else:
                out_members[name] = raw

        # 若公式被更新，移除过期 calcChain.xml 并置 fullCalcOnLoad="1"
        if formula_updated_cnt > 0:
            out_members.pop("xl/calcChain.xml", None)
            if "xl/workbook.xml" in out_members:
                wroot = ET.fromstring(out_members["xl/workbook.xml"])
                cpr = wroot.find(f"{{{NS_MAIN}}}calcPr")
                if cpr is None:
                    cpr = ET.SubElement(wroot, f"{{{NS_MAIN}}}calcPr")
                cpr.set("fullCalcOnLoad", "1")
                out_members["xl/workbook.xml"] = serialize_clean_xml(wroot)
            if "[Content_Types].xml" in out_members:
                ctroot = ET.fromstring(out_members["[Content_Types].xml"])
                for ov in list(ctroot):
                    if ov.attrib.get("PartName") == "/xl/calcChain.xml":
                        ctroot.remove(ov)
                out_members["[Content_Types].xml"] = serialize_clean_xml(ctroot, default_ns=NS_CT)
            if "xl/_rels/workbook.xml.rels" in out_members:
                wrel = ET.fromstring(out_members["xl/_rels/workbook.xml.rels"])
                for rel in list(wrel):
                    if "calcChain" in rel.attrib.get("Target", ""):
                        wrel.remove(rel)
                out_members["xl/_rels/workbook.xml.rels"] = serialize_clean_xml(wrel, default_ns=NS_PKG_REL)

        with zipfile.ZipFile(out_xlsx, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in out_members:
                    zout.writestr(item.filename, out_members[item.filename])

    # 生成还原校验报告
    total_hits = sum(hit_counter.values())
    used_codes = {k.split(" -> ", 1)[0] for k in hit_counter}
    hit_aliases = {c: names for c, names in alias_conflicts.items() if c in used_codes}

    lines = [
        "========================================================",
        "企业通用 · 表格脱敏代号反向还原校验报告",
        "========================================================",
        f"输入文件：{src_path.name}",
        f"还原成品：{out_xlsx.name}",
        f"映射表：{map_path.name if map_path and map_path.exists() else '（未提供）'}",
        f"可逆密钥库：{vault_path.name if vault_path and vault_path.exists() else '（未发现或暂未生成）'}",
        f"加载还原规则总数：{len(rev_map)} 条",
        "",
        "【一、还原汇总】",
        f"- 共还原替换：{total_hits} 处（涉及 {len(hit_counter)} 个不同代号）",
        f"- 公式内字符串同步还原：{formula_updated_cnt} 处（如 SUMIF/COUNTIF 里的代号条件）",
        f"- 工作表标签名还原：{len(sheet_renames)} 个",
        "",
        "【二、还原明细】",
    ]
    if hit_counter:
        lines.extend(f"- {k}（共 {v} 处）" for k, v in sorted(hit_counter.items(), key=lambda kv: -kv[1]))
    else:
        lines.append("- 本次未匹配到任何可还原代号（请确认表格是否已脱敏、或映射表是否完整）")

    lines += ["", "【三、多别名代号自动择优选用说明】"]
    if hit_aliases:
        for c, names in sorted(hit_aliases.items()):
            lines.append(f"- 代号 {c} 在映射表中有多个别名（{' / '.join(names)}），本次已优先还原为正式全称：【{rev_map[c]}】")
    else:
        lines.append("- 本次命中代号均为一对一唯一映射，无别名冲突")

    lines += ["", "【四、残留检查与复核提醒】"]
    if suspect_hits:
        lines.append("⚠ 检测到以下疑似未还原的代号（可能是映射表漏登，或 AI 改动了代号格式如漏写横杠）：")
        for tok, cnt in sorted(suspect_hits.items(), key=lambda kv: -kv[1]):
            lines.append(f"  * {tok}（残留 {cnt} 处）")
    else:
        lines.append("- [通过] 未检测到疑似残留的客户/供应商/可逆密钥代号")

    if legacy_mask_hits:
        total_legacy = sum(legacy_mask_hits.values())
        lines.append("")
        lines.append(f"ℹ 提示：表格中仍有 {total_legacy} 处旧版不可逆星号打码/备注清空标记（例如：{', '.join(list(legacy_mask_hits.keys())[:5])}）。")
        lines.append("  说明：旧版 **** 打码本身不含原号码，无法单靠星号反推；升级后经 1 号文件夹新脱敏的表格已改用可逆代号，后续均可 100% 还原。")

    report_path = out_dir / f"{src_path.stem}_还原校验报告.txt"
    report_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return out_xlsx, report_path


def restore_text_file(
    src_path: Path,
    out_dir: Path,
    map_path: Optional[Path],
    vault_path: Optional[Path] = None,
) -> Tuple[Path, Path]:
    """还原 .txt / .md / .csv 文本报告中的脱敏代号。"""
    rev_map, _ = build_reverse_mapping(map_path, vault_path=vault_path)
    pattern = compile_restore_regex(rev_map)
    hit_counter: Dict[str, int] = {}
    suspect_hits: Dict[str, int] = {}
    legacy_mask_hits: Dict[str, int] = {}

    raw_text = src_path.read_text(encoding="utf-8-sig", errors="replace")
    restored_text = apply_restore_text(raw_text, pattern, rev_map, hit_counter)
    _collect_residual_findings(restored_text, suspect_hits, legacy_mask_hits)

    restored_stem = _build_restored_stem(src_path.stem, pattern, rev_map, hit_counter)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_file = out_dir / f"{restored_stem}_已还原{src_path.suffix}"
    out_file.write_text(restored_text, encoding="utf-8-sig" if src_path.suffix.lower() == ".csv" else "utf-8")

    lines = [
        "========================================================",
        "企业通用 · 文档/CSV 脱敏代号反向还原校验报告",
        "========================================================",
        f"输入文件：{src_path.name}",
        f"还原成品：{out_file.name}",
        f"共还原替换：{sum(hit_counter.values())} 处（涉及 {len(hit_counter)} 个不同代号）",
        "",
    ]
    if hit_counter:
        lines.extend(f"- {k}（共 {v} 处）" for k, v in sorted(hit_counter.items(), key=lambda kv: -kv[1]))
    else:
        lines.append("- 未命中任何可还原代号")
    if suspect_hits:
        lines.append("")
        lines.append("⚠ 疑似残留代号：")
        lines.extend(f"  * {k}（{v} 处）" for k, v in sorted(suspect_hits.items(), key=lambda kv: -kv[1]))

    report_path = out_dir / f"{src_path.stem}_还原校验报告.txt"
    report_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return out_file, report_path


def main() -> None:
    parser = argparse.ArgumentParser(description="企业通用 · 表格本地脱敏、清脏列与保图拆表引擎（零第三方依赖）")
    parser.add_argument("input_xlsx", nargs="?", help="原始 .xlsx 文件路径")
    parser.add_argument("--config", dest="config_file", default=None, help="部门预设 JSON 路径（见 presets/ 目录，默认财务部预设）")
    parser.add_argument("--map", dest="map_file", default=None, help="本地《脱敏映射表.xlsx》或 .csv 路径")
    parser.add_argument("--out", dest="out_dir", default=None, help="输出目录")
    parser.add_argument("--sheet", dest="sheet_index", type=int, default=1, help="要处理的工作表序号（1-based，默认 1）")
    parser.add_argument("--max-col", dest="max_col", type=int, default=None, help="手动指定核心列最大列号")
    parser.add_argument("--split-col", dest="split_col", default=None, help="手动指定拆分依据列名或 1-based 列号")
    parser.add_argument("--split-mode", dest="split_mode", choices=["keyword_multi", "exact_value"], default=None, help="覆盖配置中的拆分模式")
    parser.add_argument("--no-split", action="store_true", help="仅脱敏清脏列，不拆分子表")
    parser.add_argument("--restore", action="store_true", help="反向还原模式：将已脱敏表格/文档中的代号还原回真实名称与信息")
    parser.add_argument("--vault", dest="vault_file", default=None, help="本地可逆还原密钥库 JSON 路径（默认与映射表同目录）")
    parser.add_argument("--make-template", dest="make_template", default=None, help="生成空白 3-Sheet《脱敏映射表_模板.xlsx》后退出")
    parser.add_argument("--init-config", dest="init_config", default=None, help="导出一份默认 JSON 配置文件模板后退出")
    args = parser.parse_args()

    if args.make_template:
        tpath = Path(args.make_template).expanduser().resolve()
        make_mapping_template(tpath)
        print(f"已生成脱敏映射表模板：{tpath}")
        return

    if args.init_config:
        cpath = Path(args.init_config).expanduser().resolve()
        cpath.parent.mkdir(parents=True, exist_ok=True)
        cpath.write_text(json.dumps(DEFAULT_CONFIG, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(f"已导出默认配置模板：{cpath}")
        return

    if not args.input_xlsx:
        parser.print_help()
        sys.exit(1)

    src = Path(args.input_xlsx).expanduser().resolve()
    if not src.exists():
        print(f"找不到输入文件：{src}", file=sys.stderr)
        sys.exit(1)

    cfg_path = Path(args.config_file).expanduser().resolve() if args.config_file else None
    cfg = load_config(cfg_path)
    if args.split_mode:
        cfg["split_mode"] = args.split_mode

    map_path = Path(args.map_file).expanduser().resolve() if args.map_file else None
    if map_path is None:
        for cand in (src.parent / "脱敏映射表.xlsx", Path(__file__).resolve().parent.parent / "脱敏映射表.xlsx"):
            if cand.exists():
                map_path = cand
                break

    vault_path = Path(args.vault_file).expanduser().resolve() if args.vault_file else None
    if vault_path is None:
        base = map_path.parent if map_path else Path(__file__).resolve().parent.parent
        vault_path = base / "本地还原密钥库_绝不上传.json"

    if args.restore:
        out_dir = Path(args.out_dir).expanduser().resolve() if args.out_dir else (src.parent / f"{src.stem.strip()}_已还原成品")
        if src.suffix.lower() == ".xlsx":
            out_file, report = restore_workbook(src, out_dir, map_path, vault_path=vault_path)
        else:
            out_file, report = restore_text_file(src, out_dir, map_path, vault_path=vault_path)
        print(f"还原完成！成品文件：{out_file}")
        print(f"校验报告：{report}\n")
        print(report.read_text(encoding="utf-8"))
        return

    out_dir = Path(args.out_dir).expanduser().resolve() if args.out_dir else (src.parent / f"{src.stem.strip()}_已脱敏处理")
    report = process_workbook(
        src,
        cfg,
        map_path,
        out_dir,
        sheet_index=args.sheet_index,
        manual_max_col=args.max_col,
        manual_split_col=args.split_col,
        no_split=args.no_split,
        vault_path=vault_path,
    )
    print(f"处理完成！输出目录：{out_dir}")
    print(f"校验报告：{report}\n")
    print(report.read_text(encoding="utf-8"))


if __name__ == "__main__":
    main()
