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
import hashlib
import json
import os
import re
import secrets
import sys
import time
import urllib.parse
import zipfile
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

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

# 精确十进制可逆缩放系数集（倒数 1/k 均为有限位十进制小数，Decimal 往返 0 尾差）
EXACT_DECIMAL_FACTORS: Tuple[str, ...] = ("0.25", "0.32", "0.4", "0.5", "0.625", "0.64", "0.8")
SCALED_WORKBOOK_MARKER = "EDW-SCALED-V32"

DEFAULT_AMOUNT_INCLUDE_KEYWORDS: Tuple[str, ...] = (
    "金额", "单价", "总价", "合价", "均价", "售价", "进价", "原价", "现价", "底价", "报价", "核价",
    "含税", "不含税", "未税", "税额", "税金", "价税", "借方", "贷方", "期初", "期末", "余额",
    "营收", "收入", "销售额", "营业额", "产值", "货值", "市值", "估值", "成本", "费用", "开支", "支出",
    "薪资", "工资", "奖金", "津贴", "补贴", "社保", "公积金", "个税", "毛利", "净利", "利润", "盈亏",
    "预算", "回款", "收款", "付款", "放款", "退款", "扣款", "罚款", "押金", "保证金", "定金", "尾款",
    "应收", "应付", "预收", "预付", "本金", "利息", "总额", "小计", "合计", "万元", "千元",
    "(元)", "（元）", "￥", "¥", "RMB", "USD",
)

DEFAULT_AMOUNT_EXCLUDE_KEYWORDS: Tuple[str, ...] = (
    "率", "占比", "比例", "系数", "比重", "指数", "倍数", "折扣",
    "数量", "件数", "箱数", "套数", "人数", "户数", "台数", "张数", "笔数", "次数",
    "序号", "单号", "编号", "代码", "编码", "凭证", "发票", "税号", "账号", "卡号", "手机", "电话", "邮编",
    "年份", "年度", "月份", "日期", "时间", "账期", "天数", "月数", "工龄", "年龄",
    "面积", "重量", "净重", "毛重", "体积", "规格", "型号",
)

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
        "reversible_tokens": True,
        "auto_register_new_entities": True,
        "entity_col_keywords": [
            "购买方名称", "购买方", "购方名称", "客户名称", "客户",
            "销方名称", "销售方名称", "供应商名称", "供应商", "外协厂", "供方名称", "厂家名称",
            "经销商名称", "经销商", "加盟商", "代理商", "门店名称",
            "收款方", "付款方", "对方户名", "对方名称", "单位名称", "公司名称", "企业名称", "合作方", "甲方", "乙方", "开户名", "户名",
            "员工姓名", "姓名", "联系人", "收货人", "收件人", "领款人",
        ],
        "mask_remark_columns": False,
        "remark_col_keywords": ["备注", "附注", "摘要"],
        "scale_amounts": False,
        "amount_scale_factor": None,
        "amount_include_keywords": list(DEFAULT_AMOUNT_INCLUDE_KEYWORDS),
        "amount_exclude_keywords": list(DEFAULT_AMOUNT_EXCLUDE_KEYWORDS),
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


def _has_exact_decimal_reciprocal(dec: Decimal) -> bool:
    """判断十进制正数 dec 的倒数 1/dec 是否也是精确有限位十进制小数（充要条件：最简分子仅含质因子 2 和 5）。"""
    if not dec.is_finite() or dec <= 0:
        return False
    num, den = dec.as_integer_ratio()
    from math import gcd
    g = gcd(num, den)
    num //= g
    while num % 2 == 0:
        num //= 2
    while num % 5 == 0:
        num //= 5
    return num == 1


def _format_decimal_clean(dec: Decimal) -> str:
    s = format(dec.normalize(), "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return "0" if s in ("", "-0") else s


def validate_scale_factor_str(raw_factor: str) -> str:
    cleaned = str(raw_factor).strip().lstrip("×xX*")
    try:
        dec = Decimal(cleaned)
    except InvalidOperation as exc:
        raise ValueError(f"非法的金额缩放系数：{raw_factor}") from exc
    if dec <= 0 or dec == 1:
        raise ValueError(f"金额缩放系数必须大于 0 且不等于 1（当前：{raw_factor}）")
    if not _has_exact_decimal_reciprocal(dec):
        raise ValueError(
            f"为保证财务金额还原 0 尾差，缩放系数倒数须为精确有限小数；请选用 {', '.join(EXACT_DECIMAL_FACTORS)}"
        )
    return _format_decimal_clean(dec)


def _sha256_path(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


class ReversibleVault:
    """本地可逆脱敏密钥库（仅存本机工具目录，绝不上传公网 AI）。
    为 6 类敏感号码与备注生成唯一确定性代号（FP-0001 / TAX-0001 / BANK-0001 等），
    并持久化精确十进制金额缩放系数记录，使脱敏后的表格在 AI 加工完毕后可以 100% 无损还原。
    """

    def __init__(self, vault_path: Path):
        self.vault_path = vault_path
        self.val_to_token: Dict[str, Dict[str, str]] = {}
        self.token_to_val: Dict[str, str] = {}
        self.counters: Dict[str, int] = {}
        self.amount_scaling: Dict[str, Any] = {"project_factor": None, "records": {}}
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
            raw_scaling = data.get("amount_scaling")
            if isinstance(raw_scaling, dict):
                pf = raw_scaling.get("project_factor")
                recs = raw_scaling.get("records")
                self.amount_scaling = {
                    "project_factor": str(pf) if pf else None,
                    "records": dict(recs) if isinstance(recs, dict) else {},
                }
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

    def get_or_init_scale_factor(self, requested_factor: Optional[str] = None) -> str:
        if requested_factor and str(requested_factor).strip().lower() not in ("", "auto", "none", "null"):
            valid = validate_scale_factor_str(str(requested_factor))
            if not self.amount_scaling.get("project_factor"):
                self.amount_scaling["project_factor"] = valid
                self.dirty = True
            return valid
        pf = self.amount_scaling.get("project_factor")
        if pf:
            try:
                return validate_scale_factor_str(str(pf))
            except ValueError:
                pass
        chosen = secrets.choice(EXACT_DECIMAL_FACTORS)
        self.amount_scaling["project_factor"] = chosen
        self.dirty = True
        return chosen

    def record_scaled_file(
        self,
        out_file: Path,
        clean_stem: str,
        factor: str,
        sheet_cols: Dict[str, List[str]],
        scaled_cells: int,
    ) -> None:
        if not out_file.exists() or scaled_cells <= 0:
            return
        sha = _sha256_path(out_file)
        recs: Dict[str, Any] = self.amount_scaling.setdefault("records", {})
        recs[sha] = {
            "file_name": out_file.name,
            "clean_stem": clean_stem,
            "factor": factor,
            "sheet_cols": sheet_cols,
            "scaled_cells": int(scaled_cells),
            "ts": int(time.time()),
        }
        if len(recs) > 200:
            ordered = sorted(recs.items(), key=lambda kv: int(kv[1].get("ts", 0)), reverse=True)[:200]
            self.amount_scaling["records"] = dict(ordered)
        self.dirty = True

    def resolve_restore_scale_factor(
        self,
        src_path: Path,
        has_xlsx_marker: bool = False,
        explicit_factor: Optional[str] = None,
        allow_project_fallback: bool = False,
    ) -> Tuple[Optional[str], str]:
        if explicit_factor and str(explicit_factor).strip().lower() not in ("", "auto", "none", "null"):
            return validate_scale_factor_str(str(explicit_factor)), "手动指定缩放系数"
        recs: Dict[str, Any] = self.amount_scaling.get("records") or {}
        if src_path.exists() and src_path.is_file() and recs:
            sha = _sha256_path(src_path)
            if sha in recs:
                rec = recs[sha]
                return str(rec["factor"]), f"文件指纹精确匹配（{rec.get('file_name', '')}）"
        stem_probe = src_path.stem
        best_rec = None
        best_key = (-1, -1)
        for rec in recs.values():
            cstem = str(rec.get("clean_stem") or "").strip()
            fname_stem = Path(str(rec.get("file_name") or "")).stem
            matched_len = 0
            if fname_stem and fname_stem in stem_probe:
                matched_len = len(fname_stem)
            elif cstem and len(cstem) >= 2 and cstem in stem_probe:
                matched_len = len(cstem)
            if matched_len > 0:
                cand_key = (matched_len, int(rec.get("ts", 0)))
                if cand_key > best_key:
                    best_key = cand_key
                    best_rec = rec
        if best_rec and (has_xlsx_marker or allow_project_fallback or best_key[0] >= 4):
            return str(best_rec["factor"]), f"同源任务文件名匹配（{best_rec.get('file_name', '')}）"
        pf = self.amount_scaling.get("project_factor")
        if pf and (has_xlsx_marker or allow_project_fallback):
            return validate_scale_factor_str(str(pf)), "本地密码本项目默认缩放系数"
        return None, ""

    def save(self) -> Optional[str]:
        if not self.dirty:
            return None
        tmp_path = self.vault_path.with_suffix(".json.tmp")
        try:
            self.vault_path.parent.mkdir(parents=True, exist_ok=True)
            payload: Dict[str, Any] = {
                "version": 2,
                "warning": "本文件为本地可逆脱敏还原密钥库，严禁上传公网 AI 或发送外网群聊。",
                "counters": self.counters,
                "token_to_val": self.token_to_val,
                "val_to_token": self.val_to_token,
            }
            if self.amount_scaling.get("project_factor") or self.amount_scaling.get("records"):
                payload["amount_scaling"] = self.amount_scaling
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


_FREE_TEXT_ORG_RE = re.compile(
    r"([\u4e00-\u9fff]{2,24}(?:有限责任公司|股份有限公司|有限公司|集团公司|合伙企业(?:[（(]有限合伙[）)])?|会计师事务所|律师事务所|商业银行|农村商业银行|农商银行)(?:[\u4e00-\u9fff]{0,12}(?:分公司|支行|分所))?)"
)
_ORG_LEADING_NOISE_RE = re.compile(
    r"^.*?(?:购买方名称|销售方名称|供应商名称|经销商名称|客户名称|单位名称|公司名称|企业名称|对方户名|对方名称|购买方|销售方|销方|购方|供应商|经销商|收款方|付款方|合作方|开户名|户名|甲方|乙方|客户|主体|抬头|单位|名称|为|是|系|与|向|给|由)"
)
_GENERIC_ORG_SKIP = {"本公司", "贵公司", "某公司", "某有限公司", "某某有限公司", "各有限公司", "其他有限公司"}


def _clean_discovered_org_candidate(raw_match: str) -> str:
    cand = raw_match.strip()
    # 若粘连了“客户购买方深圳优鲜科技有限公司”等前缀引导词，仅剥离紧贴开头的引导词
    m_lead = re.match(
        r"^(?:购买方名称|销售方名称|供应商名称|经销商名称|客户名称|单位名称|公司名称|企业名称|对方户名|对方名称|购买方|销售方|销方|购方|供应商|经销商|收款方|付款方|合作方|开户名|户名|甲方|乙方)(.+)$",
        cand,
    )
    if m_lead and len(m_lead.group(1)) >= 6:
        cand = m_lead.group(1)
    for prefix in ("为", "是", "系", "与", "向", "给", "由", "："):
        if cand.startswith(prefix) and len(cand) - len(prefix) >= 6:
            cand = cand[len(prefix):]
    return cand.strip()


def _infer_entity_prefix_from_header(col_header: str) -> str:
    h = col_header.strip()
    if any(k in h for k in ("供应商", "外协", "供方", "厂家", "承运")):
        return "GYS"
    if any(k in h for k in ("经销商", "加盟商", "代理商", "门店")):
        return "JXS"
    if any(k in h for k in ("姓名", "联系人", "收货人", "收件人", "领款人", "制表", "经办")):
        return "GR"
    return "KH"


def auto_discover_and_append_mappings(
    src_path: Path,
    map_path: Optional[Path],
    mappings: List[Tuple[str, str]],
    desens_cfg: dict,
) -> Tuple[List[Tuple[str, str]], List[Tuple[str, str, str]], Optional[str]]:
    """零配置自动建档：
    1. 扫描全工作簿所有 Sheet 的客户/供应商/经销商/姓名列，按列语义自动分配 KH-/GYS-/JXS-/GR- 代号；
    2. 兜底扫描工作表名、抬头区、共享字符串与形状文本中的标准机构全称（如“XX有限公司”），确保空手放本地首次拖表即零漏脱；
    3. 自动初始化或追加写回本机《脱敏映射表.xlsx》。
    """
    if not desens_cfg.get("auto_register_new_entities", False):
        return mappings, [], None

    entity_kws = desens_cfg.get("entity_col_keywords") or DEFAULT_CONFIG["desensitize"]["entity_col_keywords"]
    skip_vals = {"合计", "总计", "小计", "总数", "汇总", "无", "空", "-", "--", "—", "/", "N/A", "NA"}
    non_name_col_excludes = (
        "税号", "识别号", "编号", "代号", "代码", "编码", "类型", "等级", "分类", "性质",
        "地址", "电话", "手机", "邮箱", "账号", "卡号", "开户行", "行数", "数量", "金额", "余额", "比例", "占比",
    )

    existing_map: Dict[str, str] = dict(mappings)
    counters: Dict[str, int] = {"KH": 0, "GR": 0, "GYS": 0, "JXS": 0}
    for dst in existing_map.values():
        m_code = re.match(r"^(KH|GR|GYS|JXS)-(\d+)$", dst, re.IGNORECASE)
        if m_code:
            pfx = m_code.group(1).upper()
            counters[pfx] = max(counters.get(pfx, 0), int(m_code.group(2)))

    discovered_order: List[Tuple[str, str]] = []  # (entity_name, preferred_prefix)
    seen_new: Set[str] = set()

    def _enqueue(val: str, pfx: str) -> None:
        v = val.strip()
        if not v or len(v) < 2 or v in skip_vals or v in _GENERIC_ORG_SKIP:
            return
        if _ALREADY_MASKED_RE.search(v):
            return
        if v in existing_map or v in seen_new:
            return
        seen_new.add(v)
        discovered_order.append((v, pfx))

    with zipfile.ZipFile(src_path, "r") as z:
        sst = load_shared_strings(z)
        sheet_files = sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
        for sf in sheet_files:
            sroot = ET.fromstring(z.read(sf))
            entity_col_prefixes: Dict[int, str] = {}
            header_r = 0
            all_rows = sroot.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row")
            for row in all_rows:
                rnum = int(row.attrib.get("r", "0"))
                if rnum > 25:
                    break
                row_hits: Dict[int, str] = {}
                for c in row.findall(f"{{{NS_MAIN}}}c"):
                    cidx, _ = parse_cell_ref(c.attrib["r"])
                    txt = get_cell_text(c, sst).strip()
                    if txt and any(k == txt or (len(k) >= 2 and k in txt and len(txt) <= 14) for k in entity_kws):
                        if any(ex in txt for ex in non_name_col_excludes):
                            continue
                        row_hits[cidx] = _infer_entity_prefix_from_header(txt)
                if row_hits:
                    entity_col_prefixes = row_hits
                    header_r = rnum
                    break

            for row in all_rows:
                rnum = int(row.attrib.get("r", "0"))
                for c in row.findall(f"{{{NS_MAIN}}}c"):
                    cidx, _ = parse_cell_ref(c.attrib["r"])
                    val = get_cell_text(c, sst).strip()
                    if not val:
                        continue
                    if entity_col_prefixes and rnum > header_r and cidx in entity_col_prefixes:
                        # 排除表尾合计行误入
                        if any(fk in val for fk in ("合计", "总计", "小计", "制单", "复核", "审核", "审批")):
                            continue
                        _enqueue(val, entity_col_prefixes[cidx])
                    else:
                        # 抬头行或自由文本单元格中的标准法定机构全称自动兜底发现
                        for m_org in _FREE_TEXT_ORG_RE.finditer(val):
                            cand_org = _clean_discovered_org_candidate(m_org.group(1))
                            if len(cand_org) >= 6:
                                _enqueue(cand_org, "KH")

        # 兜底扫描工作表标签名与 Drawing 形状文字中的标准机构全称
        if "xl/workbook.xml" in z.namelist():
            wb_root = ET.fromstring(z.read("xl/workbook.xml"))
            for sh in wb_root.findall(f".//{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet"):
                sname = sh.attrib.get("name", "")
                for m_org in _FREE_TEXT_ORG_RE.finditer(sname):
                    cand_org = _clean_discovered_org_candidate(m_org.group(1))
                    if len(cand_org) >= 6:
                        _enqueue(cand_org, "KH")
        for df in [n for n in z.namelist() if re.match(r"xl/drawings/drawing\d+\.xml$", n)]:
            droot = ET.fromstring(z.read(df))
            for p_el in droot.iter(f"{{{NS_A}}}p"):
                ptxt = "".join(t.text or "" for t in p_el.iter(f"{{{NS_A}}}t"))
                for m_org in _FREE_TEXT_ORG_RE.finditer(ptxt):
                    cand_org = _clean_discovered_org_candidate(m_org.group(1))
                    if len(cand_org) >= 6:
                        _enqueue(cand_org, "KH")

    if not discovered_order:
        return mappings, [], None

    label_map = {"KH": "企业客户/主体", "GYS": "供应商/合作厂", "JXS": "经销商/门店", "GR": "个人/联系人"}
    new_rows: List[Tuple[str, str, str]] = []
    for name, preferred_pfx in discovered_order:
        if name in existing_map:
            continue
        if preferred_pfx == "GR" or _is_person_name(name):
            base_name = _PERSON_SUFFIX_RE.sub("", name).strip()
            if base_name and base_name in existing_map:
                code = existing_map[base_name]
            else:
                counters["GR"] += 1
                code = f"GR-{counters['GR']:03d}"
            existing_map[name] = code
            new_rows.append((name, code, "自动识别新增个人/联系人"))
            if base_name and base_name != name and base_name not in existing_map:
                existing_map[base_name] = code
                new_rows.append((base_name, code, "自动识别新增个人（无后缀同步）"))
        else:
            pfx = preferred_pfx if preferred_pfx in ("KH", "GYS", "JXS") else "KH"
            counters[pfx] = counters.get(pfx, 0) + 1
            code = f"{pfx}-{counters[pfx]:03d}"
            existing_map[name] = code
            new_rows.append((name, code, f"自动识别新增{label_map.get(pfx, '主体')}"))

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
    add_scaled_marker: bool = False,
) -> bytes:
    root = ET.fromstring(xml_bytes)
    placeholder = desens_cfg.get("core_props_replacement", "DESENSITIZED")
    has_cat = False
    for elem in root.iter():
        tag_local = elem.tag.split("}")[-1]
        if tag_local == "category":
            has_cat = True
            if add_scaled_marker:
                elem.text = SCALED_WORKBOOK_MARKER
            elif elem.text and elem.text.strip():
                elem.text = apply_replacements(elem.text, mappings, desens_cfg, hit_counter, vault=vault)
            continue
        if elem.text and elem.text.strip():
            elem.text = apply_replacements(elem.text, mappings, desens_cfg, hit_counter, vault=vault)
            if tag_local in ("creator", "lastModifiedBy"):
                elem.text = placeholder
    if add_scaled_marker and not has_cat:
        cp_ns = NAMESPACES["cp"]
        cat_el = ET.SubElement(root, f"{{{cp_ns}}}category")
        cat_el.text = SCALED_WORKBOOK_MARKER
    return serialize_clean_xml(root)


def normalize_numeric_cell_text(vtxt: str) -> str:
    """将 Excel XML 中被存为浮点或科学计数法的 11–20 位精确整数（如 13800138000.0 / 1.3800138E+10）
    规范化为纯整数串，防止手机号/银行卡/发票号漏脱敏或产生 TEL-0001.0 脏尾巴。
    """
    if not vtxt:
        return vtxt
    s = vtxt.strip()
    if s.isdigit():
        return s
    if "." in s or "e" in s or "E" in s:
        try:
            dec = Decimal(s)
            if dec.is_finite() and dec == dec.to_integral_value():
                int_str = str(int(dec))
                digits_len = len(int_str.lstrip("-"))
                if 11 <= digits_len <= 20:
                    return int_str
        except (InvalidOperation, ValueError, OverflowError):
            pass
    return s


def parse_xf_numfmt_flags(zin: zipfile.ZipFile) -> List[Dict[str, bool]]:
    """解析 xl/styles.xml 中各 cellXfs 样式索引对应的数字格式类别（百分比 %、日期时间、纯文本 @）。"""
    if "xl/styles.xml" not in zin.namelist():
        return []
    try:
        sroot = ET.fromstring(zin.read("xl/styles.xml"))
    except Exception:
        return []

    builtin_pct = {9, 10}
    builtin_dt = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))
    custom_fmts: Dict[int, str] = {}
    for nf in sroot.findall(f".//{{{NS_MAIN}}}numFmts/{{{NS_MAIN}}}numFmt"):
        try:
            nf_id = int(nf.attrib.get("numFmtId", "-1"))
            custom_fmts[nf_id] = nf.attrib.get("formatCode", "")
        except ValueError:
            continue

    flags: List[Dict[str, bool]] = []
    cell_xfs = sroot.find(f"{{{NS_MAIN}}}cellXfs")
    if cell_xfs is None:
        return flags

    for xf in cell_xfs.findall(f"{{{NS_MAIN}}}xf"):
        try:
            nf_id = int(xf.attrib.get("numFmtId", "0"))
        except ValueError:
            nf_id = 0
        is_pct = nf_id in builtin_pct
        is_dt = nf_id in builtin_dt
        is_txt = nf_id == 49
        if nf_id in custom_fmts:
            code = custom_fmts[nf_id]
            stripped = re.sub(r'"[^"]*"', "", code)
            stripped = re.sub(r"\[[^\]]*\]", "", stripped)
            stripped = re.sub(r"\\.", "", stripped)
            if "%" in stripped:
                is_pct = True
            if "@" in stripped and not any(ch in stripped for ch in ("0", "#")):
                is_txt = True
            if (not any(ch in stripped for ch in ("0", "#"))) and re.search(r"[yYmMdDhHsS]", stripped):
                is_dt = True
        flags.append({"is_percent": is_pct, "is_datetime": is_dt, "is_text": is_txt})
    return flags


def detect_amount_columns_for_sheet(
    sheet_root: ET.Element,
    sst: List[str],
    desens_cfg: dict,
    max_scan_rows: int = 25,
    max_col_limit: Optional[int] = None,
) -> Tuple[int, Dict[int, str]]:
    """探测工作表的有效表头截止行与源头金额列 {col_idx: col_title}，自动兼容横向合并表头与双行子表头。"""
    inc_kws = [k.lower() for k in (desens_cfg.get("amount_include_keywords") or DEFAULT_AMOUNT_INCLUDE_KEYWORDS)]
    exc_kws = [k.lower() for k in (desens_cfg.get("amount_exclude_keywords") or DEFAULT_AMOUNT_EXCLUDE_KEYWORDS)]

    rows_map: Dict[int, Dict[int, str]] = {}
    for row in sheet_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
        rnum = int(row.attrib.get("r", "0"))
        if rnum > max_scan_rows:
            break
        vals: Dict[int, str] = {}
        for c in row.findall(f"{{{NS_MAIN}}}c"):
            cidx, _ = parse_cell_ref(c.attrib["r"])
            if max_col_limit and cidx > max_col_limit:
                continue
            txt = get_cell_text(c, sst).strip()
            if txt:
                vals[cidx] = txt
        if vals:
            rows_map[rnum] = vals

    if not rows_map:
        return 1, {}

    # 传播表头区的横向合并单元格文本（例如 D1:F1 "合同金额"，D2 "含税" / E2 "未税" / F2 "税额"）
    for mc in sheet_root.findall(f".//{{{NS_MAIN}}}mergeCells/{{{NS_MAIN}}}mergeCell"):
        try:
            c1, r1, c2, r2 = parse_range_ref(mc.attrib.get("ref", ""))
        except ValueError:
            continue
        if r1 <= max_scan_rows and c2 > c1:
            anchor_txt = rows_map.get(r1, {}).get(c1, "")
            if anchor_txt:
                for rr in range(r1, min(r2, max_scan_rows) + 1):
                    rmap = rows_map.setdefault(rr, {})
                    for cc in range(c1, c2 + 1):
                        if max_col_limit and cc > max_col_limit:
                            continue
                        rmap.setdefault(cc, anchor_txt)

    # 优先选前 max_scan_rows 行中非空列数最多且含文字表头的行作为主表头行
    best_header_r = 1
    best_score = -1
    for rnum in sorted(rows_map.keys()):
        vals = rows_map[rnum]
        non_num_cnt = sum(1 for v in vals.values() if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", v))
        if non_num_cnt == 0:
            continue
        kw_bonus = sum(
            2 for v in vals.values() if any(ik in v.lower() for ik in inc_kws) or any(hk in v for hk in ("序号", "单号", "日期", "名称", "客户", "科目"))
        )
        score = non_num_cnt + kw_bonus
        if score > best_score:
            best_score = score
            best_header_r = rnum

    header_end_r = best_header_r
    sub_vals = rows_map.get(best_header_r + 1, {})
    if sub_vals:
        sub_non_num = sum(1 for v in sub_vals.values() if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", v))
        sub_has_amt = any(any(ik in v.lower() for ik in inc_kws) for v in sub_vals.values())
        first_col = min(rows_map[best_header_r].keys())
        if sub_has_amt and sub_non_num >= 1 and not re.fullmatch(r"\d+", sub_vals.get(first_col, "").strip()):
            header_end_r = best_header_r + 1

    all_cols = set(rows_map.get(best_header_r, {}).keys())
    if header_end_r > best_header_r:
        all_cols |= set(rows_map.get(header_end_r, {}).keys())

    amount_cols: Dict[int, str] = {}
    for cidx in sorted(all_cols):
        if max_col_limit and cidx > max_col_limit:
            continue
        p1 = rows_map.get(best_header_r, {}).get(cidx, "").strip()
        p2 = rows_map.get(header_end_r, {}).get(cidx, "").strip() if header_end_r > best_header_r else ""
        combined = f"{p1} {p2}".strip() if (p1 and p2 and p1 != p2) else (p2 or p1)
        if not combined:
            continue
        low = combined.lower()
        # 子表头若有独立语义（如主表头“销售汇总”、子表头“毛利率”或“数量”），只要任一层命中黑名单即豁免
        if any(ek in low for ek in exc_kws):
            continue
        if any(ik in low for ik in inc_kws):
            amount_cols[cidx] = combined
    return header_end_r, amount_cols


def scale_decimal_str(vtxt: str, factor_dec: Decimal, inverse: bool = False) -> Optional[str]:
    s = vtxt.strip()
    if not s:
        return None
    try:
        dec = Decimal(s)
    except InvalidOperation:
        return None
    if not dec.is_finite():
        return None
    if dec == 0:
        return "0"
    res = (dec / factor_dec) if inverse else (dec * factor_dec)
    return _format_decimal_clean(res)


_FORMULA_THRESHOLD_RE = re.compile(r"(?:>=|<=|<>|>|<|=)\s*(\d{3,}(?:\.\d+)?)\b")


def apply_amount_scaling_to_sheet(
    sheet_root: ET.Element,
    sst: List[str],
    xf_flags: List[Dict[str, bool]],
    desens_cfg: dict,
    factor_dec: Decimal,
    inverse: bool = False,
    header_end_override: Optional[int] = None,
    max_col_limit: Optional[int] = None,
) -> Tuple[List[str], int, List[str]]:
    """对工作表中命中的金额列执行精确十进制缩放或反向除以系数还原。
    - 无 <f> 公式的源头金额常量格：精确乘/除 factor_dec；
    - 金额列内含 <f> 公式的单元格：<f> 公式保持原样不改（防止单价×数量二次平方缩放），
      同步缩放其 <v> 缓存值，确保大模型 pandas/openpyxl(data_only=True) 与真机 Excel 打开重算 100% 一致；
    - 含 % 百分比格式、日期格式或命中比率/数量/单号黑名单的列一律严格豁免。
    """
    detected_end_r, amount_cols = detect_amount_columns_for_sheet(
        sheet_root, sst, desens_cfg, max_col_limit=max_col_limit
    )
    eff_header_end = max(detected_end_r, (header_end_override - 1) if header_end_override else 0)
    scaled_const_cnt = 0
    threshold_warns: List[str] = []

    if not amount_cols:
        return [], 0, []

    for row in sheet_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
        rnum = int(row.attrib.get("r", "0"))
        if rnum <= eff_header_end:
            continue
        for c in row.findall(f"{{{NS_MAIN}}}c"):
            ref = c.attrib.get("r", "")
            cidx, _ = parse_cell_ref(ref)
            f_el = c.find(f"{{{NS_MAIN}}}f")
            if (not inverse) and f_el is not None and f_el.text and len(threshold_warns) < 5:
                ftxt = f_el.text.strip()
                if re.search(r"\bIF[S]?\s*\(", ftxt, re.IGNORECASE):
                    m_th = _FORMULA_THRESHOLD_RE.search(ftxt)
                    if m_th:
                        threshold_warns.append(f"单元格 {ref} 公式「{ftxt[:48]}」含固定数值阈值 {m_th.group(1)}，金额缩放后请留意分段条件")

            if cidx not in amount_cols:
                continue

            ctype = c.attrib.get("t", "")
            if ctype not in ("", "n"):
                continue

            style_idx = -1
            if "s" in c.attrib:
                try:
                    style_idx = int(c.attrib["s"])
                except ValueError:
                    style_idx = -1
            if 0 <= style_idx < len(xf_flags):
                fl = xf_flags[style_idx]
                if fl["is_percent"] or fl["is_datetime"] or fl["is_text"]:
                    continue

            v_el = c.find(f"{{{NS_MAIN}}}v")
            if v_el is None or not v_el.text:
                continue
            new_v = scale_decimal_str(v_el.text, factor_dec, inverse=inverse)
            if new_v is not None and new_v != v_el.text.strip():
                v_el.text = new_v
                if f_el is None:
                    scaled_const_cnt += 1

    col_titles = [f"{idx_to_col(c)}列({title})" for c, title in sorted(amount_cols.items())]
    return col_titles, scaled_const_cnt, threshold_warns


def rewrite_sheet_refs_in_formula(formula: str, sheet_renames: Dict[str, str]) -> str:
    if not formula or not sheet_renames:
        return formula
    out = formula
    for old_sn, new_sn in sorted(sheet_renames.items(), key=lambda kv: len(kv[0]), reverse=True):
        escaped_new = new_sn.replace("'", "''")
        escaped_old = old_sn.replace("'", "''")
        out = out.replace(f"'{escaped_old}'!", f"'{escaped_new}'!")
        out = out.replace(f"'{old_sn}'!", f"'{escaped_new}'!")
        if re.fullmatch(r"[\w\u4e00-\u9fff]+", old_sn):
            out = re.sub(
                rf"(?<![A-Za-z0-9_\u4e00-\u9fff']){re.escape(old_sn)}!",
                f"'{escaped_new}'!",
                out,
            )
    return out


def transform_drawing_xml_texts(
    droot: ET.Element,
    text_fn: Callable[[str], str],
    residual_collector: Optional[Callable[[str], None]] = None,
) -> int:
    """双向脱敏或还原 xl/drawings/drawing*.xml 中所有形状/文本框（<a:txBody>/<a:p>/<a:t>）文字，
    兼容被拆分为多个 <a:r> 富文本片段的敏感词与代号。
    """
    changed_cnt = 0
    for p_el in droot.iter(f"{{{NS_A}}}p"):
        t_nodes = list(p_el.iter(f"{{{NS_A}}}t"))
        if not t_nodes:
            continue
        for t_el in t_nodes:
            if t_el.text:
                nt = text_fn(t_el.text)
                if nt != t_el.text:
                    t_el.text = nt
                    changed_cnt += 1
        joined = "".join(t.text or "" for t in t_nodes)
        if joined:
            final_txt = text_fn(joined)
            if final_txt != joined:
                t_nodes[0].text = final_txt
                for extra_t in t_nodes[1:]:
                    extra_t.text = ""
                changed_cnt += 1
                joined = final_txt
            if residual_collector is not None:
                residual_collector(joined)
    return changed_cnt


def transform_hyperlink_target(target: str, text_fn: Callable[[str], str]) -> str:
    if not target:
        return target
    direct = text_fn(target)
    if direct != target:
        if direct.lower().startswith(("http://", "https://")) and any(ord(c) > 127 for c in direct):
            return urllib.parse.quote(direct, safe=":/?#[]@!$&'()*+,;=-._~%")
        return direct
    if "%" in target:
        unquoted = urllib.parse.unquote(target)
        replaced = text_fn(unquoted)
        if replaced != unquoted:
            if replaced.lower().startswith("mailto:"):
                return replaced
            return urllib.parse.quote(replaced, safe=":/?#[]@!$&'()*+,;=-._~%")
    return target


def transform_rels_hyperlinks(xml_bytes: bytes, text_fn: Callable[[str], str]) -> Tuple[bytes, int]:
    """双向脱敏或还原 *.xml.rels 中的外部超链接 Target（如 mailto: 与客户专属 URL）。"""
    try:
        rroot = ET.fromstring(xml_bytes)
    except Exception:
        return xml_bytes, 0
    changed = 0
    for rel in rroot:
        rel_type = rel.attrib.get("Type", "")
        tmode = rel.attrib.get("TargetMode", "")
        if rel_type.endswith("/hyperlink") or tmode == "External":
            tgt = rel.attrib.get("Target", "")
            if tgt:
                new_tgt = transform_hyperlink_target(tgt, text_fn)
                if new_tgt != tgt:
                    rel.set("Target", new_tgt)
                    changed += 1
    if changed == 0:
        return xml_bytes, 0
    return serialize_clean_xml(rroot, default_ns=NS_PKG_REL), changed


def transform_sheet_extras(
    sh_root: ET.Element,
    text_fn: Callable[[str], str],
    sheet_renames: Optional[Dict[str, str]] = None,
    residual_collector: Optional[Callable[[str], None]] = None,
) -> int:
    """双向处理工作表内的 <hyperlink> 属性与 <headerFooter> 打印页眉页脚。"""
    changed = 0
    for hl in sh_root.findall(f".//{{{NS_MAIN}}}hyperlinks/{{{NS_MAIN}}}hyperlink"):
        for attr in ("display", "tooltip", "location"):
            val = hl.attrib.get(attr, "")
            if not val:
                continue
            new_val = val
            if attr == "location" and sheet_renames:
                new_val = rewrite_sheet_refs_in_formula(new_val, sheet_renames)
            new_val = text_fn(new_val)
            if new_val != val:
                hl.set(attr, new_val)
                changed += 1
            if residual_collector is not None:
                residual_collector(new_val)

    for hf in sh_root.findall(f".//{{{NS_MAIN}}}headerFooter"):
        for child in hf:
            if child.text and child.text.strip():
                # 隔离 Excel 页眉页脚单字母格式控制码（如 &L / &C / &R / &P / &N），防止 &C 与 KH-001 粘连成 CKH-001 触发字母边界保护
                parts = re.split(r"(&[A-Za-z])", child.text)
                rebuilt = "".join(p if (len(p) == 2 and p.startswith("&")) else text_fn(p) for p in parts)
                if rebuilt != child.text:
                    child.text = rebuilt
                    changed += 1
                if residual_collector is not None:
                    for p in re.split(r"(&[A-Za-z])", child.text):
                        if not (len(p) == 2 and p.startswith("&")):
                            residual_collector(p)
    return changed


def transform_table_xml(
    xml_bytes: bytes,
    text_fn: Callable[[str], str],
    sheet_renames: Optional[Dict[str, str]] = None,
    residual_collector: Optional[Callable[[str], None]] = None,
) -> Tuple[bytes, int]:
    """双向处理 xl/tables/table*.xml（Ctrl+T 超级表名称、tableColumn 列名缓存与计算列公式）。"""
    try:
        troot = ET.fromstring(xml_bytes)
    except Exception:
        return xml_bytes, 0
    changed = 0
    for attr in ("name", "displayName"):
        val = troot.attrib.get(attr, "")
        if val:
            nv = re.sub(r"\s+", "_", text_fn(val))
            if nv and nv != val:
                troot.set(attr, nv)
                changed += 1
            if residual_collector is not None:
                residual_collector(troot.attrib.get(attr, ""))
    for col_el in troot.findall(f".//{{{NS_MAIN}}}tableColumns/{{{NS_MAIN}}}tableColumn"):
        cname = col_el.attrib.get("name", "")
        if cname:
            nc = text_fn(cname)
            if nc != cname:
                col_el.set("name", nc)
                changed += 1
            if residual_collector is not None:
                residual_collector(col_el.attrib.get("name", ""))
        for cf_el in col_el.findall(f"{{{NS_MAIN}}}calculatedColumnFormula"):
            if cf_el.text:
                nf = cf_el.text
                if sheet_renames:
                    nf = rewrite_sheet_refs_in_formula(nf, sheet_renames)
                if nf != cf_el.text:
                    cf_el.text = nf
                    changed += 1
    if changed == 0 and residual_collector is None:
        return xml_bytes, 0
    return serialize_clean_xml(troot), changed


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
    scale_factor_dec: Optional[Decimal] = None,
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

    stats: Dict[str, Any] = {
        "kept_rows": len(keep_product_rows),
        "expected_drawings": 0,
        "actual_drawings": 0,
        "dispimg_refs": 0,
        "sheet_renames_cnt": 0,
        "drawing_text_hits": 0,
        "hyperlink_hits": 0,
        "table_header_hits": 0,
        "scaled_cols": {},
        "scaled_cells": 0,
        "threshold_warns": [],
    }

    def _desens_fn(s: str) -> str:
        return apply_replacements(s, mappings, desens_cfg, hit_counter, vault=vault)

    with zipfile.ZipFile(src_path, "r") as zin:
        sst_orig = load_shared_strings(zin)
        xf_flags = parse_xf_numfmt_flags(zin) if scale_factor_dec is not None else []

        # 预扫描 xl/workbook.xml 进行去程工作表标签名脱敏（死角 1）
        out_sheet_renames: Dict[str, str] = {}
        sheet_path_to_title: Dict[str, str] = {}
        if "xl/workbook.xml" in zin.namelist():
            wb_probe = ET.fromstring(zin.read("xl/workbook.xml"))
            rel_id_to_target: Dict[str, str] = {}
            if "xl/_rels/workbook.xml.rels" in zin.namelist():
                for rel in ET.fromstring(zin.read("xl/_rels/workbook.xml.rels")):
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "").lstrip("/")
                    if rid and tgt:
                        if not tgt.startswith("xl/"):
                            tgt = f"xl/{tgt}"
                        rel_id_to_target[rid] = tgt
            used_sheet_names: Set[str] = set()
            for sh in wb_probe.findall(f".//{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet"):
                old_sn = sh.attrib.get("name", "")
                rid = sh.attrib.get(f"{{{NS_REL}}}id", "")
                cand_sn = _sanitize_excel_sheet_name(_desens_fn(old_sn)) if old_sn else old_sn
                final_sn = old_sn
                if cand_sn and cand_sn != old_sn:
                    if cand_sn not in used_sheet_names:
                        final_sn = cand_sn
                    else:
                        seq_i = 2
                        while True:
                            suffix = f"_{seq_i}"
                            try_sn = cand_sn[: max(1, 31 - len(suffix))] + suffix
                            if try_sn not in used_sheet_names:
                                final_sn = try_sn
                                break
                            seq_i += 1
                    if final_sn != old_sn:
                        out_sheet_renames[old_sn] = final_sn
                used_sheet_names.add(final_sn)
                if rid in rel_id_to_target:
                    sheet_path_to_title[rel_id_to_target[rid]] = final_sn
        stats["sheet_renames_cnt"] = len(out_sheet_renames)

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
                            t_el.text = _desens_fn(t_el.text)

                if c.attrib.get("t", "") in ("", "n") and c.find(f"{{{NS_MAIN}}}f") is None:
                    v_el = c.find(f"{{{NS_MAIN}}}v")
                    if v_el is not None and v_el.text:
                        norm_vtxt = normalize_numeric_cell_text(v_el.text.strip())
                        new_vtxt = _desens_fn(norm_vtxt)
                        if new_vtxt != norm_vtxt:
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
                    new_ftxt = ftxt
                    if is_prod:
                        new_ftxt = rewrite_row_formula(new_ftxt, old_r, new_r)
                    elif is_footer:
                        new_ftxt = rewrite_footer_sum_formula(new_ftxt, data_start, orig_last_prod, new_last_prod)
                    if out_sheet_renames:
                        new_ftxt = rewrite_sheet_refs_in_formula(new_ftxt, out_sheet_renames)
                    if new_ftxt != ftxt:
                        f_el.text = new_ftxt
                        if is_footer:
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

        stats["table_header_hits"] += transform_sheet_extras(sheet_root, _desens_fn, sheet_renames=out_sheet_renames)
        if scale_factor_dec is not None:
            sc_cols, sc_cnt, th_warns = apply_amount_scaling_to_sheet(
                sheet_root,
                sst_orig,
                xf_flags,
                desens_cfg,
                scale_factor_dec,
                inverse=False,
                header_end_override=data_start,
                max_col_limit=max_core_col,
            )
            if sc_cols:
                sh_title = sheet_path_to_title.get(sheet_path, Path(sheet_path).stem)
                stats["scaled_cols"][sh_title] = sc_cols
            stats["scaled_cells"] += sc_cnt
            stats["threshold_warns"].extend(th_warns)

        new_row_y_emus = compute_row_y_emus(sheet_root, new_max_row)
        drawing_bytes_map: Dict[str, bytes] = {}
        drawing_rels_bytes_map: Dict[str, bytes] = {}
        kept_media_targets: Set[str] = set()

        other_drawings = [n for n in zin.namelist() if re.match(r"xl/drawings/drawing\d+\.xml$", n) and n not in drawing_files]
        for odf in other_drawings:
            odroot = ET.fromstring(zin.read(odf))
            stats["drawing_text_hits"] += transform_drawing_xml_texts(odroot, _desens_fn)
            drawing_bytes_map[odf] = serialize_clean_xml(odroot)
            orels = odf.replace("xl/drawings/", "xl/drawings/_rels/") + ".rels"
            if orels in zin.namelist():
                orels_bytes, h_cnt = transform_rels_hyperlinks(zin.read(orels), _desens_fn)
                stats["hyperlink_hits"] += h_cnt
                drawing_rels_bytes_map[orels] = orels_bytes
                for rel in ET.fromstring(orels_bytes):
                    tgt = rel.attrib.get("Target", "")
                    if tgt and rel.attrib.get("TargetMode", "") != "External":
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
                for sub_el in anc.iter():
                    for rel_attr in ("embed", "id", "link"):
                        rid = sub_el.attrib.get(f"{{{NS_REL}}}{rel_attr}")
                        if rid:
                            kept_rids.add(rid)

            stats["drawing_text_hits"] += transform_drawing_xml_texts(droot, _desens_fn)
            drawing_bytes_map[df] = serialize_clean_xml(droot)

            rels_path = df.replace("xl/drawings/", "xl/drawings/_rels/") + ".rels"
            if rels_path in zin.namelist():
                rroot = ET.fromstring(zin.read(rels_path))
                for rel in list(rroot):
                    rid = rel.attrib.get("Id", "")
                    target = rel.attrib.get("Target", "")
                    if rid in kept_rids:
                        if rel.attrib.get("Type", "").endswith("/hyperlink") or rel.attrib.get("TargetMode", "") == "External":
                            new_tgt = transform_hyperlink_target(target, _desens_fn)
                            if new_tgt != target:
                                rel.set("Target", new_tgt)
                                stats["hyperlink_hits"] += 1
                        else:
                            kept_media_targets.add(os.path.normpath(os.path.join("xl/drawings", target)).replace("\\", "/"))
                    else:
                        rroot.remove(rel)
                drawing_rels_bytes_map[rels_path] = serialize_clean_xml(rroot, default_ns=NS_PKG_REL)

        # 预处理副表工作表，以便在写出 docProps/core.xml 前汇总完准确的金额缩放计数
        other_sheet_bytes_map: Dict[str, bytes] = {}
        for name in zin.namelist():
            if name != sheet_path and re.match(r"xl/worksheets/sheet\d+\.xml$", name):
                other_root = ET.fromstring(zin.read(name))
                expand_shared_formulas(other_root)
                mask_remark_cells_in_sheet(other_root, sst_orig, desens_cfg, hit_counter, vault=vault)
                for c_el in other_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row/{{{NS_MAIN}}}c"):
                    if c_el.attrib.get("t") == "inlineStr":
                        for t_el in c_el.iter(f"{{{NS_MAIN}}}t"):
                            if t_el.text:
                                t_el.text = _desens_fn(t_el.text)
                    elif c_el.attrib.get("t", "") in ("", "n") and c_el.find(f"{{{NS_MAIN}}}f") is None:
                        v_el = c_el.find(f"{{{NS_MAIN}}}v")
                        if v_el is not None and v_el.text:
                            norm_vtxt = normalize_numeric_cell_text(v_el.text.strip())
                            new_vtxt = _desens_fn(norm_vtxt)
                            if new_vtxt != norm_vtxt:
                                c_el.set("t", "inlineStr")
                                c_el.remove(v_el)
                                is_el = ET.SubElement(c_el, f"{{{NS_MAIN}}}is")
                                t_el = ET.SubElement(is_el, f"{{{NS_MAIN}}}t")
                                t_el.text = new_vtxt
                    f_el = c_el.find(f"{{{NS_MAIN}}}f")
                    if f_el is not None and f_el.text and out_sheet_renames:
                        nf = rewrite_sheet_refs_in_formula(f_el.text, out_sheet_renames)
                        if nf != f_el.text:
                            f_el.text = nf
                stats["table_header_hits"] += transform_sheet_extras(other_root, _desens_fn, sheet_renames=out_sheet_renames)
                if scale_factor_dec is not None:
                    sc_cols, sc_cnt, th_warns = apply_amount_scaling_to_sheet(
                        other_root, sst_orig, xf_flags, desens_cfg, scale_factor_dec, inverse=False
                    )
                    if sc_cols:
                        sh_title = sheet_path_to_title.get(name, Path(name).stem)
                        stats["scaled_cols"][sh_title] = sc_cols
                    stats["scaled_cells"] += sc_cnt
                    stats["threshold_warns"].extend(th_warns)
                other_sheet_bytes_map[name] = serialize_clean_xml(other_root)

        has_cellimages = any("cellimages.xml" in n.lower() for n in zin.namelist())
        if has_cellimages:
            for n in zin.namelist():
                if n.startswith("xl/media/"):
                    kept_media_targets.add(n)

        add_scaled_marker = bool(scale_factor_dec is not None and stats["scaled_cells"] > 0)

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
                elif name in other_sheet_bytes_map:
                    data = other_sheet_bytes_map[name]
                elif name in drawing_bytes_map:
                    data = drawing_bytes_map[name]
                elif name in drawing_rels_bytes_map:
                    data = drawing_rels_bytes_map[name]
                elif re.match(r"xl/worksheets/_rels/sheet\d+\.xml\.rels$", name):
                    data, h_cnt = transform_rels_hyperlinks(zin.read(name), _desens_fn)
                    stats["hyperlink_hits"] += h_cnt
                elif re.match(r"xl/tables/table\d+\.xml$", name):
                    data, tb_cnt = transform_table_xml(zin.read(name), _desens_fn, sheet_renames=out_sheet_renames)
                    stats["table_header_hits"] += tb_cnt
                elif name == "xl/sharedStrings.xml":
                    data = desensitize_shared_strings(zin.read(name), mappings, desens_cfg, hit_counter, vault=vault)
                elif name == "docProps/core.xml":
                    data = desensitize_core_props(
                        zin.read(name), mappings, desens_cfg, hit_counter, vault=vault, add_scaled_marker=add_scaled_marker
                    )
                elif "comments" in name.lower() and name.endswith(".xml"):
                    c_txt = zin.read(name).decode("utf-8", errors="ignore")
                    data = _desens_fn(c_txt).encode("utf-8")
                elif name == "xl/workbook.xml":
                    wroot = ET.fromstring(zin.read(name))
                    if out_sheet_renames:
                        for sh in wroot.findall(f".//{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet"):
                            old_sn = sh.attrib.get("name", "")
                            if old_sn in out_sheet_renames:
                                sh.set("name", out_sheet_renames[old_sn])
                        for dn in wroot.findall(f".//{{{NS_MAIN}}}definedNames/{{{NS_MAIN}}}definedName"):
                            if dn.text:
                                dn.text = rewrite_sheet_refs_in_formula(dn.text, out_sheet_renames)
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
    desens_cfg = cfg["desensitize"]
    if map_path is None and desens_cfg.get("auto_register_new_entities", False):
        base_dir = vault_path.parent if vault_path else Path(__file__).resolve().parent.parent
        map_path = base_dir / "脱敏映射表.xlsx"

    mappings = load_mapping_file(map_path)
    hit_counter: Dict[str, int] = {}

    need_vault = bool(desens_cfg.get("reversible_tokens", False)) or bool(desens_cfg.get("scale_amounts", False))
    vault: Optional[ReversibleVault] = None
    if need_vault:
        if vault_path is None:
            base = map_path.parent if map_path else Path(__file__).resolve().parent.parent
            vault_path = base / "本地还原密钥库_绝不上传.json"
        vault = ReversibleVault(vault_path)

    scale_factor_str: Optional[str] = None
    scale_factor_dec: Optional[Decimal] = None
    if desens_cfg.get("scale_amounts", False) and vault is not None:
        scale_factor_str = vault.get_or_init_scale_factor(desens_cfg.get("amount_scale_factor"))
        scale_factor_dec = Decimal(scale_factor_str)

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
        src_path,
        master_out,
        sheet_path,
        drawing_files,
        struct,
        struct["product_rows"],
        mappings,
        desens_cfg,
        hit_counter,
        vault=vault,
        scale_factor_dec=scale_factor_dec,
    )
    if vault is not None and scale_factor_str and master_stats.get("scaled_cells", 0) > 0:
        vault.record_scaled_file(
            master_out, clean_stem, scale_factor_str, master_stats.get("scaled_cols", {}), int(master_stats["scaled_cells"])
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
                src_path,
                sub_out,
                sheet_path,
                drawing_files,
                struct,
                cat_rows[cat_name],
                mappings,
                desens_cfg,
                hit_counter,
                vault=vault,
                scale_factor_dec=scale_factor_dec,
            )
            if vault is not None and scale_factor_str and st.get("scaled_cells", 0) > 0:
                vault.record_scaled_file(
                    sub_out, f"{cat_name}_{clean_stem}", scale_factor_str, st.get("scaled_cols", {}), int(st["scaled_cells"])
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
    if scale_factor_str:
        sc_cells = int(master_stats.get("scaled_cells", 0))
        sc_cols_map: Dict[str, List[str]] = master_stats.get("scaled_cols", {})
        cols_desc = "；".join(f"{sn}: {', '.join(cs)}" for sn, cs in sc_cols_map.items()) if sc_cols_map else "未检测到匹配的金额列"
        lines.append(
            f"- [可逆金额缩放] 已启用精确十进制等比缩放（系数 ×{scale_factor_str}），共缩放 {sc_cells} 处源头金额常量（{cols_desc}）；毛利率/占比与公式结构保持不变，回程可 0 尾差还原"
        )
        for tw in master_stats.get("threshold_warns", []):
            lines.append(f"  * ℹ 公式阈值提醒：{tw}")
    deep_total = (
        int(master_stats.get("sheet_renames_cnt", 0))
        + int(master_stats.get("drawing_text_hits", 0))
        + int(master_stats.get("hyperlink_hits", 0))
        + int(master_stats.get("table_header_hits", 0))
    )
    if deep_total > 0:
        lines.append(
            f"- [深层死角清理] 共处理 {deep_total} 处（工作表名 {master_stats['sheet_renames_cnt']} 个 | 形状/文本框 {master_stats['drawing_text_hits']} 处 | 超链接底层地址 {master_stats['hyperlink_hits']} 处 | 超级表/页眉页脚 {master_stats['table_header_hits']} 处）"
        )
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


class FuzzyRestoreIndex:
    """AI 改写代号两级容错还原索引：
    仅针对密码本已收录的标准前缀代号（如 KH-001 / GYS-002 / FP-0001 / BZ-0001）建立安全容错表，
    兼容连字符缺失/变形（KH001 / KH_001 / KH—001 / KH 001）、大小写（kh-001）、全半角备注括号（【备注：BZ0001】）
    及唯一无歧义前导零简写（KH-1 -> KH-001，存在多候选冲突时拒绝猜测并交由残留告警标红）。
    """

    def __init__(self, rev_map: Dict[str, str]):
        self.known_prefixes: Set[str] = set()
        self.exact_digits: Dict[Tuple[str, str], str] = {}
        self.unique_int: Dict[Tuple[str, str], str] = {}

        digits_buckets: Dict[Tuple[str, str], List[str]] = {}
        int_buckets: Dict[Tuple[str, str], List[str]] = {}

        for code in rev_map:
            m = re.match(r"^([A-Za-z]{2,6})-(\d+)$", code)
            if not m:
                continue
            pfx_u = m.group(1).upper()
            dig = m.group(2)
            int_key = str(int(dig))
            self.known_prefixes.add(pfx_u)
            digits_buckets.setdefault((pfx_u, dig), []).append(code)
            int_buckets.setdefault((pfx_u, int_key), []).append(code)

        for k, codes in digits_buckets.items():
            if len(codes) == 1:
                self.exact_digits[k] = codes[0]
        for k, codes in int_buckets.items():
            if len(codes) == 1:
                self.unique_int[k] = codes[0]


_FUZZY_REMARK_WRAP_RE = re.compile(
    r"[\[【]\s*(红冲)?备注\s*[:：]\s*([A-Za-z]{2,6})\s*[-_—–\s]?\s*(\d+)\s*[\]】]",
    re.IGNORECASE,
)
_FUZZY_STD_CODE_RE = re.compile(r"(?<![A-Za-z0-9])([A-Za-z]{2,6})([-_—–\s]?)(\d+)(?![A-Za-z0-9])")


def build_fuzzy_restore_index(rev_map: Dict[str, str]) -> Optional[FuzzyRestoreIndex]:
    if not rev_map:
        return None
    idx = FuzzyRestoreIndex(rev_map)
    return idx if idx.known_prefixes else None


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
    fuzzy_index: Optional[FuzzyRestoreIndex] = None,
    fuzzy_hit_counter: Optional[Dict[str, int]] = None,
) -> str:
    if not text or (pattern is None and fuzzy_index is None):
        return text

    out = text
    if pattern is not None:
        def _repl(m: re.Match) -> str:
            code = m.group(0)
            orig = rev_map[code]
            hit_counter[f"{code} -> {orig}"] = hit_counter.get(f"{code} -> {orig}", 0) + 1
            return orig

        out = pattern.sub(_repl, out)

    if fuzzy_index is None or not out:
        return out

    def _remark_fuzzy_repl(m: re.Match) -> str:
        raw_tok = m.group(0)
        is_hc = bool(m.group(1))
        pfx_u = m.group(2).upper()
        dig = m.group(3)
        if pfx_u not in fuzzy_index.known_prefixes:
            return raw_tok
        canon_tok = fuzzy_index.exact_digits.get((pfx_u, dig)) or fuzzy_index.unique_int.get((pfx_u, str(int(dig))))
        if not canon_tok:
            return raw_tok
        wrap_key = f"[{'红冲' if is_hc else ''}备注:{canon_tok}]"
        used_key = wrap_key if wrap_key in rev_map else (canon_tok if canon_tok in rev_map else None)
        if not used_key:
            return raw_tok
        orig = rev_map[used_key]
        hit_counter[f"{used_key} -> {orig}"] = hit_counter.get(f"{used_key} -> {orig}", 0) + 1
        if fuzzy_hit_counter is not None:
            fkey = f"{raw_tok} (容错匹配 {used_key}) -> {orig}"
            fuzzy_hit_counter[fkey] = fuzzy_hit_counter.get(fkey, 0) + 1
        return orig

    out = _FUZZY_REMARK_WRAP_RE.sub(_remark_fuzzy_repl, out)

    def _std_fuzzy_repl(m: re.Match) -> str:
        raw_tok = m.group(0)
        pfx_u = m.group(1).upper()
        sep = m.group(2)
        dig = m.group(3)
        if pfx_u not in fuzzy_index.known_prefixes:
            return raw_tok
        canon_code = fuzzy_index.exact_digits.get((pfx_u, dig))
        if canon_code is None and sep != "":
            canon_code = fuzzy_index.unique_int.get((pfx_u, str(int(dig))))
        if not canon_code or canon_code not in rev_map:
            return raw_tok
        orig = rev_map[canon_code]
        hit_counter[f"{canon_code} -> {orig}"] = hit_counter.get(f"{canon_code} -> {orig}", 0) + 1
        if fuzzy_hit_counter is not None:
            fkey = f"{raw_tok} (容错匹配 {canon_code}) -> {orig}"
            fuzzy_hit_counter[fkey] = fuzzy_hit_counter.get(fkey, 0) + 1
        return orig

    return _FUZZY_STD_CODE_RE.sub(_std_fuzzy_repl, out)


def restore_formula_string_literals(
    formula: str,
    pattern: Optional[re.Pattern],
    rev_map: Dict[str, str],
    hit_counter: Dict[str, int],
    fuzzy_index: Optional[FuzzyRestoreIndex] = None,
    fuzzy_hit_counter: Optional[Dict[str, int]] = None,
) -> str:
    """仅替换 Excel 公式中双引号字符串字面量内的代号（如 SUMIF(B:B,"KH-001",E:E)），不碰单元格地址与函数名。"""
    if not formula or (pattern is None and fuzzy_index is None) or '"' not in formula:
        return formula

    def _lit_repl(m: re.Match) -> str:
        inner = m.group(1).replace('""', '"')
        restored = apply_restore_text(
            inner, pattern, rev_map, hit_counter, fuzzy_index=fuzzy_index, fuzzy_hit_counter=fuzzy_hit_counter
        )
        if restored == inner:
            return m.group(0)
        return '"' + restored.replace('"', '""') + '"'

    return _FORMULA_STR_LITERAL_RE.sub(_lit_repl, formula)


_TEXT_CURRENCY_PREFIX_RE = re.compile(
    r"([¥￥]|(?<![A-Za-z])(?:RMB|CNY)\s*|人民币\s*)([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)(\s*(?:亿元|万元|千元|元|亿|万)?)(?!\s*[%％])"
)
_TEXT_CURRENCY_SUFFIX_RE = re.compile(
    r"(?<![¥￥A-Za-z0-9_.\-公纪单])([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)(\s*(?:亿元|万元|千元|元))(?!(?:素|旦|年|宵|气|勋|首|凶|老|\s*[%％]))"
)


def _unscale_formatted_number_token(num_str: str, factor_dec: Decimal) -> Optional[str]:
    has_comma = "," in num_str
    raw_clean = num_str.replace(",", "")
    orig_decimals = len(raw_clean.split(".", 1)[1]) if "." in raw_clean else 0
    try:
        dec = Decimal(raw_clean)
    except InvalidOperation:
        return None
    if not dec.is_finite() or dec == 0:
        return None
    restored = dec / factor_dec
    clean_s = _format_decimal_clean(restored)
    sign = ""
    if clean_s.startswith(("-", "+")):
        sign, clean_s = clean_s[0], clean_s[1:]
    if "." in clean_s:
        int_part, frac_part = clean_s.split(".", 1)
    else:
        int_part, frac_part = clean_s, ""
    if orig_decimals > len(frac_part):
        frac_part = frac_part.ljust(orig_decimals, "0")
    if has_comma:
        int_part = f"{int(int_part):,}"
    return f"{sign}{int_part}.{frac_part}" if frac_part else f"{sign}{int_part}"


def restore_scaled_amounts_in_text(
    text: str,
    factor_dec: Decimal,
) -> Tuple[str, int, List[str]]:
    """还原 .md / .txt 分析报告中带明确货币符号或金额单位的缩放数值，严格保护 % 百分比与非货币词。"""
    if not text:
        return text, 0, []
    samples: List[str] = []
    cnt = 0

    # 用唯一占位避免货币前缀已还原的数字被后缀正则二次除系数
    guarded_tokens: List[str] = []

    def _pfx_repl(m: re.Match) -> str:
        nonlocal cnt
        pfx, num_s, unit = m.group(1), m.group(2), m.group(3)
        unscaled = _unscale_formatted_number_token(num_s, factor_dec)
        if unscaled is None or unscaled == num_s:
            return m.group(0)
        cnt += 1
        final_s = f"{pfx}{unscaled}{unit}"
        if len(samples) < 12:
            samples.append(f"{m.group(0)} -> {final_s}")
        idx = len(guarded_tokens)
        guarded_tokens.append(final_s)
        return f"\x00AMT_GUARD_{idx}\x00"

    stage1 = _TEXT_CURRENCY_PREFIX_RE.sub(_pfx_repl, text)

    def _sfx_repl(m: re.Match) -> str:
        nonlocal cnt
        num_s, unit = m.group(1), m.group(2)
        unscaled = _unscale_formatted_number_token(num_s, factor_dec)
        if unscaled is None or unscaled == num_s:
            return m.group(0)
        cnt += 1
        final_s = f"{unscaled}{unit}"
        if len(samples) < 12:
            samples.append(f"{m.group(0)} -> {final_s}")
        return final_s

    stage2 = _TEXT_CURRENCY_SUFFIX_RE.sub(_sfx_repl, stage1)
    for idx, val in enumerate(guarded_tokens):
        stage2 = stage2.replace(f"\x00AMT_GUARD_{idx}\x00", val)
    return stage2, cnt, samples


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


def _build_restored_stem(
    src_stem: str,
    pattern: Optional[re.Pattern],
    rev_map: Dict[str, str],
    hit_counter: Dict[str, int],
    fuzzy_index: Optional[FuzzyRestoreIndex] = None,
    fuzzy_hit_counter: Optional[Dict[str, int]] = None,
) -> str:
    stem = src_stem.strip()
    stem = re.sub(r"^00_", "", stem)
    stem = re.sub(r"_已脱敏清脏列$", "", stem)
    stem = re.sub(r"_已脱敏$", "", stem)
    stem = apply_restore_text(
        stem, pattern, rev_map, hit_counter, fuzzy_index=fuzzy_index, fuzzy_hit_counter=fuzzy_hit_counter
    )
    stem = re.sub(r"[\\/:*?\"<>|]", "_", stem).strip()
    return stem or "表格"


def restore_workbook(
    src_path: Path,
    out_dir: Path,
    map_path: Optional[Path],
    vault_path: Optional[Path] = None,
    fuzzy_restore: bool = True,
    restore_amounts: bool = True,
    explicit_scale_factor: Optional[str] = None,
) -> Tuple[Path, Path]:
    """无损还原 .xlsx 表格中的脱敏代号、OOXML 深层节点与等比缩放金额，保留全部工作表、样式、公式、合并单元格与图片。
    返回 (还原后xlsx路径, 还原校验报告路径)。
    """
    eff_vault_path = vault_path
    if eff_vault_path is None:
        base = map_path.parent if map_path else Path(__file__).resolve().parent.parent
        eff_vault_path = base / "本地还原密钥库_绝不上传.json"

    rev_map, alias_conflicts = build_reverse_mapping(map_path, vault_path=eff_vault_path)
    pattern = compile_restore_regex(rev_map)
    fuzzy_index = build_fuzzy_restore_index(rev_map) if fuzzy_restore else None
    hit_counter: Dict[str, int] = {}
    fuzzy_hit_counter: Dict[str, int] = {}
    suspect_hits: Dict[str, int] = {}
    legacy_mask_hits: Dict[str, int] = {}
    formula_updated_cnt = 0
    deep_restored_cnt = 0
    sheet_renames: Dict[str, str] = {}
    restored_amount_cells = 0
    restored_amount_cols: Dict[str, List[str]] = {}
    resolved_factor_str: Optional[str] = None
    resolved_factor_source = ""

    def _rest_fn(s: str) -> str:
        return apply_restore_text(
            s, pattern, rev_map, hit_counter, fuzzy_index=fuzzy_index, fuzzy_hit_counter=fuzzy_hit_counter
        )

    def _res_collect(s: str) -> None:
        _collect_residual_findings(s, suspect_hits, legacy_mask_hits)

    restored_stem = _build_restored_stem(
        src_path.stem, pattern, rev_map, hit_counter, fuzzy_index=fuzzy_index, fuzzy_hit_counter=fuzzy_hit_counter
    )
    out_dir.mkdir(parents=True, exist_ok=True)
    out_xlsx = out_dir / f"{restored_stem}_已还原.xlsx"

    with zipfile.ZipFile(src_path, "r") as zin:
        has_xlsx_marker = False
        if "docProps/core.xml" in zin.namelist():
            try:
                cprobe = ET.fromstring(zin.read("docProps/core.xml"))
                for el in cprobe.iter():
                    if el.text and el.text.strip() == SCALED_WORKBOOK_MARKER:
                        has_xlsx_marker = True
                        break
            except Exception:
                pass

        scale_factor_dec: Optional[Decimal] = None
        if restore_amounts and ((eff_vault_path and eff_vault_path.exists()) or explicit_scale_factor):
            vault_obj = ReversibleVault(eff_vault_path) if (eff_vault_path and eff_vault_path.exists()) else ReversibleVault(out_dir / "_tmp_empty_vault.json")
            resolved_factor_str, resolved_factor_source = vault_obj.resolve_restore_scale_factor(
                src_path,
                has_xlsx_marker=has_xlsx_marker,
                explicit_factor=explicit_scale_factor,
                allow_project_fallback=False,
            )
            if resolved_factor_str:
                scale_factor_dec = Decimal(resolved_factor_str)

        xf_flags = parse_xf_numfmt_flags(zin) if scale_factor_dec is not None else []
        sst_orig = load_shared_strings(zin)

        # 预先检查工作表名称是否含代号，并建立 sheet_path -> sheet_title 映射
        sheet_path_to_title: Dict[str, str] = {}
        if "xl/workbook.xml" in zin.namelist():
            wb_probe = ET.fromstring(zin.read("xl/workbook.xml"))
            rel_id_to_target: Dict[str, str] = {}
            if "xl/_rels/workbook.xml.rels" in zin.namelist():
                for rel in ET.fromstring(zin.read("xl/_rels/workbook.xml.rels")):
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "").lstrip("/")
                    if rid and tgt:
                        if not tgt.startswith("xl/"):
                            tgt = f"xl/{tgt}"
                        rel_id_to_target[rid] = tgt
            used_names: Set[str] = set()
            for sh in wb_probe.findall(f".//{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet"):
                old_name = sh.attrib.get("name", "")
                rid = sh.attrib.get(f"{{{NS_REL}}}id", "")
                new_name = _rest_fn(old_name) if (pattern is not None or fuzzy_index is not None) else old_name
                chosen_name = old_name
                if new_name != old_name:
                    safe_name = _sanitize_excel_sheet_name(new_name)
                    if safe_name and safe_name not in used_names:
                        sheet_renames[old_name] = safe_name
                        chosen_name = safe_name
                used_names.add(chosen_name)
                _res_collect(chosen_name)
                if rid in rel_id_to_target:
                    sheet_path_to_title[rel_id_to_target[rid]] = chosen_name

        # 先处理 sharedStrings.xml 以便表头金额列识别使用最新还原后的字符串表
        out_members: Dict[str, bytes] = {}
        sst_restored = list(sst_orig)
        if "xl/sharedStrings.xml" in zin.namelist():
            sroot = ET.fromstring(zin.read("xl/sharedStrings.xml"))
            sst_restored = []
            for si in sroot.findall(f"{{{NS_MAIN}}}si"):
                t_nodes = list(si.iter(f"{{{NS_MAIN}}}t"))
                full_text = "".join(t.text or "" for t in t_nodes)
                if not full_text:
                    sst_restored.append("")
                    continue
                for t_el in t_nodes:
                    if t_el.text:
                        nt = _rest_fn(t_el.text)
                        if nt != t_el.text:
                            t_el.text = nt
                            if nt.startswith(" ") or nt.endswith(" ") or "\n" in nt:
                                t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                joined_after = "".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t"))
                final_text = _rest_fn(joined_after)
                if final_text != joined_after:
                    for child in list(si):
                        si.remove(child)
                    t_new = ET.SubElement(si, f"{{{NS_MAIN}}}t")
                    if final_text.startswith(" ") or final_text.endswith(" ") or "\n" in final_text:
                        t_new.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    t_new.text = final_text
                    joined_after = final_text
                _res_collect(joined_after)
                sst_restored.append(joined_after)
            out_members["xl/sharedStrings.xml"] = serialize_clean_xml(sroot)

        # 第一遍写回其余全部归档成员（完全保留原表布局、列宽、行高、样式、图片与公式）
        for item in zin.infolist():
            name = item.filename
            if name == "xl/sharedStrings.xml":
                continue
            raw = zin.read(name)

            if re.match(r"xl/worksheets/sheet\d+\.xml$", name):
                sh_root = ET.fromstring(raw)
                for c_el in sh_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row/{{{NS_MAIN}}}c"):
                    ctype = c_el.attrib.get("t", "")
                    if ctype == "inlineStr":
                        t_nodes = list(c_el.iter(f"{{{NS_MAIN}}}t"))
                        for t_el in t_nodes:
                            if t_el.text:
                                nt = _rest_fn(t_el.text)
                                if nt != t_el.text:
                                    t_el.text = nt
                                    if nt.startswith(" ") or nt.endswith(" ") or "\n" in nt:
                                        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        joined = "".join(t.text or "" for t in c_el.iter(f"{{{NS_MAIN}}}t"))
                        final_txt = _rest_fn(joined)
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
                        _res_collect(joined)
                    elif ctype == "str":
                        v_el = c_el.find(f"{{{NS_MAIN}}}v")
                        if v_el is not None and v_el.text:
                            nt = _rest_fn(v_el.text)
                            if nt != v_el.text:
                                v_el.text = nt
                            _res_collect(v_el.text)

                    f_el = c_el.find(f"{{{NS_MAIN}}}f")
                    if f_el is not None and f_el.text:
                        orig_f = f_el.text
                        new_f = restore_formula_string_literals(
                            orig_f, pattern, rev_map, hit_counter, fuzzy_index=fuzzy_index, fuzzy_hit_counter=fuzzy_hit_counter
                        )
                        if sheet_renames:
                            new_f = rewrite_sheet_refs_in_formula(new_f, sheet_renames)
                        if new_f != orig_f:
                            f_el.text = new_f
                            formula_updated_cnt += 1
                            v_el = c_el.find(f"{{{NS_MAIN}}}v")
                            if v_el is not None and scale_factor_dec is None:
                                c_el.remove(v_el)

                deep_restored_cnt += transform_sheet_extras(
                    sh_root, _rest_fn, sheet_renames=sheet_renames, residual_collector=_res_collect
                )

                if scale_factor_dec is not None:
                    sc_cols, sc_cnt, _ = apply_amount_scaling_to_sheet(
                        sh_root, sst_restored, xf_flags, DEFAULT_CONFIG["desensitize"], scale_factor_dec, inverse=True
                    )
                    if sc_cols:
                        sh_title = sheet_path_to_title.get(name, Path(name).stem)
                        restored_amount_cols[sh_title] = sc_cols
                    restored_amount_cells += sc_cnt

                out_members[name] = serialize_clean_xml(sh_root)

            elif re.match(r"xl/drawings/drawing\d+\.xml$", name):
                try:
                    droot = ET.fromstring(raw)
                    deep_restored_cnt += transform_drawing_xml_texts(droot, _rest_fn, residual_collector=_res_collect)
                    out_members[name] = serialize_clean_xml(droot)
                except Exception:
                    out_members[name] = raw

            elif re.match(r"xl/(?:worksheets|drawings)/_rels/.+\.xml\.rels$", name):
                new_rels, h_cnt = transform_rels_hyperlinks(raw, _rest_fn)
                deep_restored_cnt += h_cnt
                out_members[name] = new_rels

            elif re.match(r"xl/tables/table\d+\.xml$", name):
                new_tb, tb_cnt = transform_table_xml(
                    raw, _rest_fn, sheet_renames=sheet_renames, residual_collector=_res_collect
                )
                deep_restored_cnt += tb_cnt
                out_members[name] = new_tb

            elif ("comments" in name.lower()) and name.endswith(".xml"):
                try:
                    croot = ET.fromstring(raw)
                    for t_el in croot.iter():
                        if t_el.tag.split("}")[-1] == "t" and t_el.text:
                            nt = _rest_fn(t_el.text)
                            if nt != t_el.text:
                                t_el.text = nt
                            _res_collect(t_el.text)
                    out_members[name] = serialize_clean_xml(croot)
                except Exception:
                    out_members[name] = raw

            elif name == "docProps/core.xml":
                try:
                    proot = ET.fromstring(raw)
                    for el in proot.iter():
                        if el.text and el.text.strip():
                            if el.text.strip() in ("DESENSITIZED", SCALED_WORKBOOK_MARKER):
                                el.text = ""
                            else:
                                el.text = _rest_fn(el.text)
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
                    for dn in wroot.findall(f".//{{{NS_MAIN}}}definedNames/{{{NS_MAIN}}}definedName"):
                        if dn.text:
                            dn.text = rewrite_sheet_refs_in_formula(dn.text, sheet_renames)
                out_members[name] = serialize_clean_xml(wroot)

            else:
                out_members[name] = raw

        # 若公式或缩放金额被更新，移除过期 calcChain.xml 并置 fullCalcOnLoad="1"
        if formula_updated_cnt > 0 or restored_amount_cells > 0:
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
    fuzzy_total = sum(fuzzy_hit_counter.values())
    exact_total = max(0, total_hits - fuzzy_total)
    used_codes = {k.split(" -> ", 1)[0] for k in hit_counter}
    hit_aliases = {c: names for c, names in alias_conflicts.items() if c in used_codes}

    lines = [
        "========================================================",
        "企业通用 · 表格脱敏代号反向还原校验报告",
        "========================================================",
        f"输入文件：{src_path.name}",
        f"还原成品：{out_xlsx.name}",
        f"映射表：{map_path.name if map_path and map_path.exists() else '（未提供）'}",
        f"可逆密钥库：{eff_vault_path.name if eff_vault_path and eff_vault_path.exists() else '（未发现或暂未生成）'}",
        f"加载还原规则总数：{len(rev_map)} 条",
        "",
        "【一、还原汇总】",
        f"- 共还原替换：{total_hits} 处（涉及 {len(hit_counter)} 个不同代号；其中精确匹配 {exact_total} 处，AI 变形容错还原 {fuzzy_total} 处）",
        f"- 公式内字符串同步还原：{formula_updated_cnt} 处（如 SUMIF/COUNTIF 里的代号条件）",
        f"- 工作表标签名还原：{len(sheet_renames)} 个",
    ]
    if deep_restored_cnt > 0:
        lines.append(f"- 深层节点同步还原：{deep_restored_cnt} 处（形状/文本框、超链接地址、超级表列名或页眉页脚）")
    if resolved_factor_str and restored_amount_cells > 0:
        cols_desc = "；".join(f"{sn}: {', '.join(cs)}" for sn, cs in restored_amount_cols.items())
        lines.append(
            f"- 等比缩放金额还原：{restored_amount_cells} 处（按系数 ÷{resolved_factor_str} 精确十进制 0 尾差还原，来源：{resolved_factor_source}；{cols_desc}）"
        )

    lines += ["", "【二、还原明细】"]
    if hit_counter:
        lines.extend(f"- {k}（共 {v} 处）" for k, v in sorted(hit_counter.items(), key=lambda kv: -kv[1]))
    else:
        lines.append("- 本次未匹配到任何可还原代号（请确认表格是否已脱敏、或映射表是否完整）")

    if fuzzy_hit_counter:
        lines += ["", "【二.5、AI 改写代号容错还原明细】"]
        lines.extend(f"- {k}（共 {v} 处）" for k, v in sorted(fuzzy_hit_counter.items(), key=lambda kv: -kv[1]))

    lines += ["", "【三、多别名代号自动择优选用说明】"]
    if hit_aliases:
        for c, names in sorted(hit_aliases.items()):
            lines.append(f"- 代号 {c} 在映射表中有多个别名（{' / '.join(names)}），本次已优先还原为正式全称：【{rev_map[c]}】")
    else:
        lines.append("- 本次命中代号均为一对一唯一映射，无别名冲突")

    lines += ["", "【四、残留检查与复核提醒】"]
    if suspect_hits:
        lines.append("⚠ 检测到以下疑似未还原的代号（可能是映射表漏登，或存在多候选编号歧义需人工核对）：")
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
    fuzzy_restore: bool = True,
    restore_amounts: bool = False,
    explicit_scale_factor: Optional[str] = None,
) -> Tuple[Path, Path]:
    """还原 .txt / .md / .csv 文本报告中的脱敏代号（可选同步还原带货币单位的等比缩放金额）。"""
    eff_vault_path = vault_path
    if eff_vault_path is None:
        base = map_path.parent if map_path else Path(__file__).resolve().parent.parent
        eff_vault_path = base / "本地还原密钥库_绝不上传.json"

    rev_map, _ = build_reverse_mapping(map_path, vault_path=eff_vault_path)
    pattern = compile_restore_regex(rev_map)
    fuzzy_index = build_fuzzy_restore_index(rev_map) if fuzzy_restore else None
    hit_counter: Dict[str, int] = {}
    fuzzy_hit_counter: Dict[str, int] = {}
    suspect_hits: Dict[str, int] = {}
    legacy_mask_hits: Dict[str, int] = {}

    raw_text = src_path.read_text(encoding="utf-8-sig", errors="replace")
    restored_text = apply_restore_text(
        raw_text, pattern, rev_map, hit_counter, fuzzy_index=fuzzy_index, fuzzy_hit_counter=fuzzy_hit_counter
    )

    amt_restored_cnt = 0
    amt_samples: List[str] = []
    resolved_factor_str: Optional[str] = None
    if (restore_amounts or explicit_scale_factor) and src_path.suffix.lower() in (".md", ".txt"):
        if (eff_vault_path and eff_vault_path.exists()) or explicit_scale_factor:
            vault_obj = ReversibleVault(eff_vault_path) if (eff_vault_path and eff_vault_path.exists()) else ReversibleVault(out_dir / "_tmp_empty_vault.json")
            resolved_factor_str, _ = vault_obj.resolve_restore_scale_factor(
                src_path,
                has_xlsx_marker=False,
                explicit_factor=explicit_scale_factor,
                allow_project_fallback=True,
            )
            if resolved_factor_str:
                restored_text, amt_restored_cnt, amt_samples = restore_scaled_amounts_in_text(
                    restored_text, Decimal(resolved_factor_str)
                )

    _collect_residual_findings(restored_text, suspect_hits, legacy_mask_hits)

    restored_stem = _build_restored_stem(
        src_path.stem, pattern, rev_map, hit_counter, fuzzy_index=fuzzy_index, fuzzy_hit_counter=fuzzy_hit_counter
    )
    out_dir.mkdir(parents=True, exist_ok=True)
    out_file = out_dir / f"{restored_stem}_已还原{src_path.suffix}"
    out_file.write_text(restored_text, encoding="utf-8-sig" if src_path.suffix.lower() == ".csv" else "utf-8")

    total_hits = sum(hit_counter.values())
    fuzzy_total = sum(fuzzy_hit_counter.values())
    exact_total = max(0, total_hits - fuzzy_total)
    lines = [
        "========================================================",
        "企业通用 · 文档/CSV 脱敏代号反向还原校验报告",
        "========================================================",
        f"输入文件：{src_path.name}",
        f"还原成品：{out_file.name}",
        f"共还原替换：{total_hits} 处（涉及 {len(hit_counter)} 个不同代号；其中精确匹配 {exact_total} 处，AI 变形容错还原 {fuzzy_total} 处）",
    ]
    if resolved_factor_str and amt_restored_cnt > 0:
        lines.append(f"等比缩放金额还原：{amt_restored_cnt} 处（按系数 ÷{resolved_factor_str} 还原货币数值，百分比 % 已保护豁免）")
    lines.append("")
    if hit_counter:
        lines.extend(f"- {k}（共 {v} 处）" for k, v in sorted(hit_counter.items(), key=lambda kv: -kv[1]))
    else:
        lines.append("- 未命中任何可还原代号")
    if fuzzy_hit_counter:
        lines += ["", "【AI 改写代号容错还原明细】"]
        lines.extend(f"- {k}（共 {v} 处）" for k, v in sorted(fuzzy_hit_counter.items(), key=lambda kv: -kv[1]))
    if amt_samples:
        lines += ["", "【文本货币金额还原示例】"]
        lines.extend(f"- {s}" for s in amt_samples)
    if suspect_hits:
        lines.append("")
        lines.append("⚠ 疑似残留代号：")
        lines.extend(f"  * {k}（{v} 处）" for k, v in sorted(suspect_hits.items(), key=lambda kv: -kv[1]))

    report_path = out_dir / f"{src_path.stem}_还原校验报告.txt"
    report_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return out_file, report_path


def main() -> None:
    parser = argparse.ArgumentParser(description="企业通用 · 表格本地脱敏、清脏列与保图拆表引擎 v3.2（零第三方依赖）")
    parser.add_argument("input_xlsx", nargs="?", help="原始 .xlsx（或待还原的 .xlsx/.md/.txt/.csv）文件路径")
    parser.add_argument("--config", dest="config_file", default=None, help="部门预设 JSON 路径（见 presets/ 目录，默认财务部预设）")
    parser.add_argument("--map", dest="map_file", default=None, help="本地《脱敏映射表.xlsx》或 .csv 路径（首次运行若不存在将自动初始化）")
    parser.add_argument("--out", dest="out_dir", default=None, help="输出目录")
    parser.add_argument("--sheet", dest="sheet_index", type=int, default=1, help="要处理的工作表序号（1-based，默认 1）")
    parser.add_argument("--max-col", dest="max_col", type=int, default=None, help="手动指定核心列最大列号")
    parser.add_argument("--split-col", dest="split_col", default=None, help="手动指定拆分依据列名或 1-based 列号")
    parser.add_argument("--split-mode", dest="split_mode", choices=["keyword_multi", "exact_value"], default=None, help="覆盖配置中的拆分模式")
    parser.add_argument("--no-split", action="store_true", help="仅脱敏清脏列，不拆分子表")
    parser.add_argument("--scale-amounts", action="store_true", help="启用可逆金额等比缩放（保毛利率/占比/公式，回程 0 尾差还原）")
    parser.add_argument("--scale-factor", dest="scale_factor", default=None, help=f"指定精确十进制金额缩放系数（可选 {', '.join(EXACT_DECIMAL_FACTORS)}，默认自动复用或生成项目系数）")
    parser.add_argument("--restore", action="store_true", help="反向还原模式：将已脱敏表格/文档中的代号及缩放金额还原回真实值")
    parser.add_argument("--strict-restore", action="store_true", help="还原时关闭 AI 改写代号容错匹配，仅执行精确字符串匹配")
    parser.add_argument("--no-restore-amounts", action="store_true", help="还原 .xlsx 时跳过等比缩放金额还原")
    parser.add_argument("--restore-text-amounts", action="store_true", help="还原 .md/.txt 文本报告时同步按缩放系数还原带货币单位的金额")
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
    if args.scale_amounts or args.scale_factor:
        cfg["desensitize"]["scale_amounts"] = True
    if args.scale_factor:
        cfg["desensitize"]["amount_scale_factor"] = args.scale_factor

    tool_root = Path(__file__).resolve().parent.parent
    map_path = Path(args.map_file).expanduser().resolve() if args.map_file else None
    if map_path is None:
        for cand in (src.parent / "脱敏映射表.xlsx", tool_root / "脱敏映射表.xlsx"):
            if cand.exists():
                map_path = cand
                break
        if map_path is None:
            map_path = tool_root / "脱敏映射表.xlsx"

    vault_path = Path(args.vault_file).expanduser().resolve() if args.vault_file else None
    if vault_path is None:
        base = map_path.parent if map_path else tool_root
        vault_path = base / "本地还原密钥库_绝不上传.json"

    if args.restore:
        out_dir = Path(args.out_dir).expanduser().resolve() if args.out_dir else (src.parent / f"{src.stem.strip()}_已还原成品")
        fuzzy = not args.strict_restore
        if src.suffix.lower() == ".xlsx":
            out_file, report = restore_workbook(
                src,
                out_dir,
                map_path,
                vault_path=vault_path,
                fuzzy_restore=fuzzy,
                restore_amounts=(not args.no_restore_amounts),
                explicit_scale_factor=args.scale_factor,
            )
        else:
            out_file, report = restore_text_file(
                src,
                out_dir,
                map_path,
                vault_path=vault_path,
                fuzzy_restore=fuzzy,
                restore_amounts=bool(args.restore_text_amounts or args.scale_factor),
                explicit_scale_factor=args.scale_factor,
            )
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
