#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
本地表格双向脱敏与还原工作台 v3.0 端到端自动化测试（全程仅使用合成假数据）
========================================================================
覆盖范围：
1. HTTP API 上传脱敏 -> 下载验 0 泄密 -> 模拟 AI 加列与 SUMIF 公式 -> 上传还原 -> 验 100% 还原与公式同步；
2. 批量多文件上传、.zip 打包下载、旧版 .xls 拦截提示、.md 文本还原与疑似残留代号标红；
3. 本地密码本（脱敏映射表.xlsx）搜索/新增/修改/删除、自动备份、空值与多对一重复代号冲突拦截；
4. 本地可逆密钥库默认防肩窥遮罩与一键备份下载；
5. 仅绑定 127.0.0.1 安全检查、端口自动探测、禁止导入 cgi 模块；
6. 原有 v2.0 CLI 与 folder_watcher.py 双向中转站回归测试。
"""

from __future__ import annotations

import io
import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import workbench_server as wb  # noqa: E402


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def build_synthetic_finance_xlsx(path: Path) -> None:
    """生成纯合成假数据财务表格（绝不含任何真实企业/客户数据）。"""
    ct = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="测试对账明细" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '</Relationships>'
    )
    rows = [
        ["序号", "购买方名称", "发票号", "纳税人识别号", "银行账号", "联系电话", "邮箱", "金额", "备注"],
        ["1", "测试科技有限公司", "24442000000123456789", "91440101MA59ABCD12", "6222021234567890123", "13800138000", "demo@example.com", "1000", "预付测试款项"],
        ["2", "王小明", "24442000000987654321", "91440101MA59DEMO99", "6228489876543210987", "13900139000", "sample@example.org", "2500", "红冲原测试订单"],
    ]
    row_xml_parts: List[str] = []
    for r_idx, vals in enumerate(rows, start=1):
        cells = []
        for c_idx, val in enumerate(vals, start=1):
            col = chr(64 + c_idx)
            if r_idx > 1 and c_idx == 8:
                cells.append(f'<c r="{col}{r_idx}"><v>{val}</v></c>')
            else:
                cells.append(f'<c r="{col}{r_idx}" t="inlineStr"><is><t>{val}</t></is></c>')
        row_xml_parts.append(f'<row r="{r_idx}">{"".join(cells)}</row>')
    row_xml_parts.append(
        '<row r="4"><c r="A4" t="inlineStr"><is><t>合计</t></is></c><c r="H4"><f>SUM(H2:H3)</f><v>3500</v></c></row>'
    )
    sheet1 = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{"".join(row_xml_parts)}</sheetData></worksheet>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", workbook_xml)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/worksheets/sheet1.xml", sheet1)


def simulate_ai_edit_xlsx(src_xlsx: Path, dst_xlsx: Path, customer_code: str, add_residual_code: Optional[str] = None) -> None:
    """模拟公网 AI 在脱敏表格中新增统计列与 SUMIF 公式，并可把工作表改名为含代号名称。"""
    with zipfile.ZipFile(src_xlsx, "r") as zin:
        members = {item.filename: zin.read(item.filename) for item in zin.infolist()}

    # 1) 在 sheet1.xml 新增 J 列（AI 汇总列）与 SUMIF 公式
    sroot = ET.fromstring(members["xl/worksheets/sheet1.xml"])
    sd = sroot.find(f"{{{NS_MAIN}}}sheetData")
    assert sd is not None
    rows = sd.findall(f"{{{NS_MAIN}}}row")

    # 表头 J1
    c_h = ET.SubElement(rows[0], f"{{{NS_MAIN}}}c", {"r": "J1", "t": "inlineStr"})
    ET.SubElement(ET.SubElement(c_h, f"{{{NS_MAIN}}}is"), f"{{{NS_MAIN}}}t").text = "AI分类汇总"

    # 第 2 行 J2 加 SUMIF 公式引用客户代号
    c_f = ET.SubElement(rows[1], f"{{{NS_MAIN}}}c", {"r": "J2"})
    ET.SubElement(c_f, f"{{{NS_MAIN}}}f").text = f'SUMIF(B2:B3,"{customer_code}",H2:H3)'
    ET.SubElement(c_f, f"{{{NS_MAIN}}}v").text = "1000"

    # 可选：在第 3 行 J3 写入一个未登记代号，用于验证残留标红检测
    if add_residual_code:
        c_res = ET.SubElement(rows[2], f"{{{NS_MAIN}}}c", {"r": "J3", "t": "inlineStr"})
        ET.SubElement(ET.SubElement(c_res, f"{{{NS_MAIN}}}is"), f"{{{NS_MAIN}}}t").text = f"待确认-{add_residual_code}"

    members["xl/worksheets/sheet1.xml"] = ET.tostring(sroot, encoding="utf-8", xml_declaration=True)

    # 2) 把工作表名改为含代号的名称，验证工作表名同步还原
    wroot = ET.fromstring(members["xl/workbook.xml"])
    sh_el = wroot.find(f".//{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet")
    assert sh_el is not None
    sh_el.set("name", f"{customer_code}_汇总")
    members["xl/workbook.xml"] = ET.tostring(wroot, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(dst_xlsx, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, raw in members.items():
            zout.writestr(name, raw)


def encode_multipart(fields: Dict[str, str], files: List[Tuple[str, str, bytes]]) -> Tuple[str, bytes]:
    boundary = f"----WorkbenchTestBoundary{uuid.uuid4().hex}"
    chunks: List[bytes] = []
    for k, v in fields.items():
        chunks.append(f"--{boundary}\r\n".encode("utf-8"))
        chunks.append(f'Content-Disposition: form-data; name="{k}"\r\n\r\n'.encode("utf-8"))
        chunks.append(v.encode("utf-8") + b"\r\n")
    for field_name, filename, data in files:
        chunks.append(f"--{boundary}\r\n".encode("utf-8"))
        chunks.append(
            f'Content-Disposition: form-data; name="{field_name}"; filename="{filename}"\r\n'
            f"Content-Type: application/octet-stream\r\n\r\n".encode("utf-8")
        )
        chunks.append(data + b"\r\n")
    chunks.append(f"--{boundary}--\r\n".encode("utf-8"))
    return f"multipart/form-data; boundary={boundary}", b"".join(chunks)


class WorkbenchE2ETest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="edw_v3_e2e_"))
        self.kit_dir = self.tmp_dir / "kit"
        self.kit_dir.mkdir(parents=True, exist_ok=True)
        shutil.copytree(REPO_ROOT / "presets", self.kit_dir / "presets")
        shutil.copy2(REPO_ROOT / "脱敏映射表_模板.xlsx", self.kit_dir / "脱敏映射表_模板.xlsx")

        os.environ["WORKBENCH_QUIET"] = "1"
        self.httpd, self.port = wb.create_server(port=19100, base_dir=self.kit_dir)
        self.base_url = f"http://127.0.0.1:{self.port}"
        self.thread = threading.Thread(target=self.httpd.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self) -> None:
        self.httpd.shutdown()
        self.httpd.server_close()
        self.thread.join(timeout=3)
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def _request(
        self, method: str, path: str, body: Optional[bytes] = None, headers: Optional[Dict[str, str]] = None
    ) -> Tuple[int, bytes, Dict[str, str]]:
        req = urllib.request.Request(f"{self.base_url}{path}", data=body, method=method, headers=headers or {})
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                return resp.status, resp.read(), dict(resp.headers.items())
        except urllib.error.HTTPError as err:
            return err.code, err.read(), dict(err.headers.items())

    def test_01_security_and_no_cgi(self) -> None:
        # 1) 仅绑定 127.0.0.1
        self.assertEqual(self.httpd.server_address[0], "127.0.0.1")
        # 2) 不依赖 cgi 模块
        src_text = (SCRIPTS_DIR / "workbench_server.py").read_text(encoding="utf-8")
        self.assertNotIn("import cgi", src_text)
        self.assertNotIn("from cgi ", src_text)
        # 3) 健康检查与端口自动探测
        status, raw, _ = self._request("GET", "/api/health")
        self.assertEqual(status, 200)
        health = json.loads(raw.decode("utf-8"))
        self.assertEqual(health["host"], "127.0.0.1")
        self.assertEqual(health["version"], wb.APP_VERSION)
        self.assertTrue(wb.check_existing_workbench(self.port, self.kit_dir))

        # 占用当前端口时应自动向上探测
        httpd2, port2 = wb.create_server(port=self.port, base_dir=self.kit_dir)
        try:
            self.assertGreater(port2, self.port)
            self.assertEqual(httpd2.server_address[0], "127.0.0.1")
        finally:
            httpd2.server_close()

        # 首页 HTML 正常返回
        st_idx, html_raw, _ = self._request("GET", "/")
        self.assertEqual(st_idx, 200)
        self.assertIn("纯本机 127.0.0.1 运行", html_raw.decode("utf-8"))

    def test_02_full_http_roundtrip_ai_formula_and_zero_leak(self) -> None:
        src_xlsx = self.tmp_dir / "合成财务测试表_2026年12月.xlsx"
        build_synthetic_finance_xlsx(src_xlsx)
        secrets = [
            "测试科技有限公司",
            "王小明",
            "24442000000123456789",
            "91440101MA59ABCD12",
            "6222021234567890123",
            "13800138000",
            "demo@example.com",
            "预付测试款项",
            "红冲原测试订单",
        ]

        # 1) 上传脱敏（含同时夹带一个旧版 .xls 测试拦截提示）
        ctype, body = encode_multipart(
            {
                "preset": "finance",
                "reversible_tokens": "true",
                "mask_remark_columns": "true",
                "split_enabled": "false",
                "auto_register_new_entities": "true",
            },
            [
                ("files", src_xlsx.name, src_xlsx.read_bytes()),
                ("files", "旧版测试表.xls", b"dummy-xls"),
            ],
        )
        st, raw, _ = self._request("POST", "/api/desensitize", body=body, headers={"Content-Type": ctype})
        self.assertEqual(st, 200)
        des_resp = json.loads(raw.decode("utf-8"))
        self.assertTrue(des_resp["ok"])
        self.assertEqual(des_resp["succeeded_count"], 1)
        self.assertEqual(des_resp["failed_count"], 1)
        self.assertEqual(des_resp["auto_new_count"], 2)
        self.assertGreaterEqual(des_resp["total_replacements"], 10)

        # 验证 .xls 给出了明确另存提示
        xls_entry = [f for f in des_resp["files"] if f["input_name"] == "旧版测试表.xls"][0]
        self.assertFalse(xls_entry["ok"])
        self.assertIn(".xlsx", xls_entry["error"])

        # 2) 下载脱敏成品 .xlsx 并验证 0 泄密
        dl_url = des_resp["primary_download_url"]
        self.assertIsNotNone(dl_url)
        st_dl, desens_bytes, _ = self._request("GET", dl_url)
        self.assertEqual(st_dl, 200)
        desens_path = self.tmp_dir / "downloaded_desens.xlsx"
        desens_path.write_bytes(desens_bytes)

        with zipfile.ZipFile(desens_path, "r") as z:
            self.assertIsNone(z.testzip())
            desens_xml = "\n".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
        for secret in secrets:
            self.assertNotIn(secret, desens_xml, f"脱敏成品发现泄密：{secret}")

        # 同样验证 zip 打包下载
        st_zip, zip_bytes, _ = self._request("GET", des_resp["bundle_download_url"])
        self.assertEqual(st_zip, 200)
        with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
            self.assertGreaterEqual(len(zf.namelist()), 2)

        # 找出 测试科技有限公司 分配到的代号（通常 KH-001）
        st_m, raw_m, _ = self._request("GET", "/api/mappings?q=" + urllib.parse.quote("测试科技有限公司"))
        self.assertEqual(st_m, 200)
        m_data = json.loads(raw_m.decode("utf-8"))
        self.assertEqual(len(m_data["rows"]), 1)
        kh_code = m_data["rows"][0]["code"]

        # 3) 模拟 AI 新增列、SUMIF 公式、改工作表名为含代号，并插入 1 个未登记残留代号 KH-999
        ai_xlsx = self.tmp_dir / "AI加工完成_脱敏表.xlsx"
        simulate_ai_edit_xlsx(desens_path, ai_xlsx, customer_code=kh_code, add_residual_code="KH-999")

        # 同步准备一份 AI 写的 Markdown 摘要报告测试文本还原
        ai_md = f"# AI 财务分析摘要\n\n重点客户：{kh_code}，发票号已核对，待补录代号：KH-999。\n".encode("utf-8")

        # 4) 上传至回程还原台
        ctype2, body2 = encode_multipart(
            {},
            [
                ("files", ai_xlsx.name, ai_xlsx.read_bytes()),
                ("files", "AI分析报告.md", ai_md),
            ],
        )
        st2, raw2, _ = self._request("POST", "/api/restore", body=body2, headers={"Content-Type": ctype2})
        self.assertEqual(st2, 200)
        res_resp = json.loads(raw2.decode("utf-8"))
        self.assertTrue(res_resp["ok"])
        self.assertEqual(res_resp["succeeded_count"], 2)
        self.assertGreaterEqual(res_resp["total_restored"], 10)
        self.assertEqual(res_resp["formula_synced"], 1)
        self.assertEqual(res_resp["sheets_renamed"], 1)
        self.assertTrue(res_resp["has_residuals"])
        self.assertTrue(any(r["token"] == "KH-999" for r in res_resp["residual_suspects"]))

        # 5) 下载还原后的 Excel，验证 100% 还原 + SUMIF 公式条件同步 + 工作表名还原
        xlsx_res = [f for f in res_resp["files"] if f["input_name"] == ai_xlsx.name][0]
        st_r, restored_bytes, _ = self._request("GET", xlsx_res["outputs"][0]["download_url"])
        self.assertEqual(st_r, 200)
        with zipfile.ZipFile(io.BytesIO(restored_bytes), "r") as z:
            self.assertIsNone(z.testzip())
            all_restored_xml = "\n".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
            sheet1_xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
            wb_xml = z.read("xl/workbook.xml").decode("utf-8")

        for secret in secrets:
            self.assertIn(secret, all_restored_xml, f"还原成品缺少真实字段：{secret}")
        self.assertIn('SUMIF(B2:B3,"测试科技有限公司",H2:H3)', sheet1_xml)
        self.assertIn('name="测试科技有限公司_汇总"', wb_xml)

        # 6) 下载还原后的 Markdown，验证文本还原
        md_res = [f for f in res_resp["files"] if f["input_name"] == "AI分析报告.md"][0]
        st_md, restored_md_bytes, _ = self._request("GET", md_res["outputs"][0]["download_url"])
        self.assertEqual(st_md, 200)
        self.assertIn("重点客户：测试科技有限公司", restored_md_bytes.decode("utf-8"))

        # 7) 验证本地可逆密钥库默认防肩窥遮罩（不泄露明文敏感号）+ 可正常备份下载
        st_v, raw_v, _ = self._request("GET", "/api/vault")
        self.assertEqual(st_v, 200)
        v_data = json.loads(raw_v.decode("utf-8"))
        self.assertGreaterEqual(v_data["total"], 10)
        self.assertNotIn("24442000000123456789", raw_v.decode("utf-8"))
        self.assertNotIn("13800138000", raw_v.decode("utf-8"))
        self.assertNotIn("预付测试款项", raw_v.decode("utf-8"))

        st_vb, vb_bytes, _ = self._request("GET", "/api/vault/backup")
        self.assertEqual(st_vb, 200)
        self.assertIn("token_to_val", json.loads(vb_bytes.decode("utf-8")))

        st_cb, cb_bytes, _ = self._request("GET", "/api/codebook/backup")
        self.assertEqual(st_cb, 200)
        with zipfile.ZipFile(io.BytesIO(cb_bytes), "r") as zcb:
            names = set(zcb.namelist())
            self.assertIn("脱敏映射表.xlsx", names)
            self.assertIn("本地还原密钥库_绝不上传.json", names)

    def test_03_mapping_crud_backup_and_conflict_blocking(self) -> None:
        # 1) 新增合法映射
        payload = json.dumps({"sheet_index": 1, "source": "合成供应链有限公司", "code": "KH-888", "note": "测试新增"}).encode("utf-8")
        st, raw, _ = self._request("POST", "/api/mappings", body=payload, headers={"Content-Type": "application/json"})
        self.assertEqual(st, 200)
        resp = json.loads(raw.decode("utf-8"))
        self.assertTrue(resp["ok"])
        row_num = resp["row"]["row_num"]

        # 确认写入前已自动生成备份文件
        baks = list((self.kit_dir / "_workbench_backups").glob("脱敏映射表_*.xlsx.bak"))
        self.assertGreaterEqual(len(baks), 1)

        # 2) 空值拦截
        bad_empty = json.dumps({"sheet_index": 1, "source": "", "code": "KH-889"}).encode("utf-8")
        st_e, _, _ = self._request("POST", "/api/mappings", body=bad_empty, headers={"Content-Type": "application/json"})
        self.assertEqual(st_e, 400)

        # 3) 多对一重复代号冲突拦截
        bad_dup_code = json.dumps({"sheet_index": 2, "source": "另一家合成测试公司", "code": "KH-888"}).encode("utf-8")
        st_c, raw_c, _ = self._request("POST", "/api/mappings", body=bad_dup_code, headers={"Content-Type": "application/json"})
        self.assertEqual(st_c, 409)
        self.assertIn("冲突", json.loads(raw_c.decode("utf-8"))["error"])

        # 4) 重复原名称拦截
        bad_dup_src = json.dumps({"sheet_index": 1, "source": "合成供应链有限公司", "code": "KH-890"}).encode("utf-8")
        st_s, _, _ = self._request("POST", "/api/mappings", body=bad_dup_src, headers={"Content-Type": "application/json"})
        self.assertEqual(st_s, 409)

        # 5) 修改映射并验证持久化
        upd = json.dumps({
            "sheet_index": 1,
            "row_num": row_num,
            "source": "合成供应链集团有限公司",
            "code": "KH-888A",
            "note": "已更新备注",
        }).encode("utf-8")
        st_u, raw_u, _ = self._request("PUT", "/api/mappings", body=upd, headers={"Content-Type": "application/json"})
        self.assertEqual(st_u, 200)
        self.assertTrue(json.loads(raw_u.decode("utf-8"))["ok"])

        st_q, raw_q, _ = self._request("GET", "/api/mappings?q=KH-888A")
        self.assertEqual(st_q, 200)
        rows = json.loads(raw_q.decode("utf-8"))["rows"]
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["source"], "合成供应链集团有限公司")

        # 6) 删除映射
        del_body = json.dumps({"sheet_index": 1, "row_num": row_num}).encode("utf-8")
        st_d, raw_d, _ = self._request("DELETE", "/api/mappings", body=del_body, headers={"Content-Type": "application/json"})
        self.assertEqual(st_d, 200)
        self.assertTrue(json.loads(raw_d.decode("utf-8"))["ok"])

    def test_04_cli_and_folder_watcher_regression(self) -> None:
        # 独立临时目录测试原有 CLI + folder_watcher.py --once 回归
        reg_dir = self.tmp_dir / "reg_kit"
        shutil.copytree(REPO_ROOT / "scripts", reg_dir / "scripts")
        shutil.copytree(REPO_ROOT / "presets", reg_dir / "presets")
        shutil.copy2(REPO_ROOT / "脱敏映射表_模板.xlsx", reg_dir / "脱敏映射表.xlsx")

        src_xlsx = self.tmp_dir / "回归测试表.xlsx"
        build_synthetic_finance_xlsx(src_xlsx)

        # CLI 去程 + 回程
        cli_out = self.tmp_dir / "cli_out"
        subprocess.run(
            [sys.executable, str(reg_dir / "scripts/excel_desensitize.py"), str(src_xlsx),
             "--config", str(reg_dir / "presets/finance.json"), "--map", str(reg_dir / "脱敏映射表.xlsx"),
             "--out", str(cli_out)],
            check=True, capture_output=True, text=True,
        )
        des_files = list(cli_out.glob("*.xlsx"))
        self.assertEqual(len(des_files), 1)

        cli_res = self.tmp_dir / "cli_res"
        subprocess.run(
            [sys.executable, str(reg_dir / "scripts/excel_desensitize.py"), str(des_files[0]),
             "--restore", "--map", str(reg_dir / "脱敏映射表.xlsx"), "--out", str(cli_res)],
            check=True, capture_output=True, text=True,
        )
        self.assertEqual(len(list(cli_res.glob("*.xlsx"))), 1)

        # folder_watcher --once 双向回归
        station = self.tmp_dir / "station"
        (station / "1_把原始财务表拖进这里").mkdir(parents=True)
        shutil.copy2(src_xlsx, station / "1_把原始财务表拖进这里" / "监控回归测试.xlsx")
        subprocess.run(
            [sys.executable, str(reg_dir / "scripts/folder_watcher.py"), "--once", "--station", str(station)],
            check=True, capture_output=True, text=True,
        )
        st_des = list((station / "2_脱敏成品（可发AI）").glob("*.xlsx"))
        self.assertEqual(len(st_des), 1)
        shutil.copy2(st_des[0], station / "4_把AI做完的表拖进这里（还原）" / st_des[0].name)
        subprocess.run(
            [sys.executable, str(reg_dir / "scripts/folder_watcher.py"), "--once", "--station", str(station)],
            check=True, capture_output=True, text=True,
        )
        st_rest = list((station / "5_还原后的真实成品").glob("*.xlsx"))
        self.assertEqual(len(st_rest), 1)


if __name__ == "__main__":
    unittest.main(verbosity=2)
