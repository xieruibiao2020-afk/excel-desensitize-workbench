#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
企业财务 · 一键本地还原启动器（零命令行，支持双击选文件 / 拖入多文件批量还原真实名称与信息）
"""

from __future__ import annotations

import os
import sys
import traceback
from pathlib import Path
from typing import List, Optional

BASE_DIR = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import excel_desensitize as engine  # noqa: E402

TEXT_EXTS = {".txt", ".md", ".csv"}


def pick_files_gui() -> Optional[List[Path]]:
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception:
        return None

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    paths = filedialog.askopenfilenames(
        title="企业财务 · 请选择要还原真实名称与信息的表格或文档（可多选）",
        filetypes=[
            ("Excel 工作簿与文档 (*.xlsx;*.csv;*.md;*.txt)", "*.xlsx;*.csv;*.md;*.txt"),
            ("Excel 工作簿 (*.xlsx)", "*.xlsx"),
            ("所有文件 (*.*)", "*.*"),
        ],
    )
    root.destroy()
    return [Path(p) for p in paths]


def show_message(title: str, text: str, is_error: bool = False) -> None:
    if os.environ.get("KIT_NO_GUI") == "1":
        print(f"[{title}]\n{text}")
        return
    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        if is_error:
            messagebox.showerror(title, text)
        else:
            messagebox.showinfo(title, text)
        root.destroy()
    except Exception:
        print(f"[{title}]\n{text}")


def main() -> int:
    args = [a for a in sys.argv[1:] if a.strip()]
    if args:
        files = [Path(a).expanduser().resolve() for a in args]
    else:
        picked = pick_files_gui()
        if picked is None:
            print("[提示] 当前便携 Python 环境未内置 tkinter 文件弹窗，自动为您启动 v3.2 本地 Web 拖放工作台...")
            import workbench_server
            return workbench_server.main()
        if not picked:
            print("未选择文件，已取消。")
            return 0
        files = picked

    map_path = BASE_DIR / "脱敏映射表.xlsx"
    if not map_path.exists():
        map_path = None
    vault_path = BASE_DIR / "本地还原密钥库_绝不上传.json"
    if not vault_path.exists():
        vault_path = None

    succeeded: List[tuple[Path, Path, Path]] = []
    failed: List[tuple[Path, str]] = []

    for f in files:
        if not f.exists():
            failed.append((f, "文件不存在"))
            continue
        ext = f.suffix.lower()
        if ext == ".xls":
            failed.append((f, "暂不支持旧版 .xls 格式，请先在 Excel/WPS 中另存为 .xlsx 再还原"))
            continue
        if ext != ".xlsx" and ext not in TEXT_EXTS:
            failed.append((f, f"不支持的文件格式：{f.suffix}（仅支持 .xlsx / .csv / .md / .txt）"))
            continue

        out_dir = f.parent / f"{f.stem.strip()}_已还原成品"
        try:
            if ext == ".xlsx":
                out_file, report_path = engine.restore_workbook(
                    src_path=f,
                    out_dir=out_dir,
                    map_path=map_path,
                    vault_path=vault_path,
                )
            else:
                out_file, report_path = engine.restore_text_file(
                    src_path=f,
                    out_dir=out_dir,
                    map_path=map_path,
                    vault_path=vault_path,
                )
            succeeded.append((f, out_file, report_path))
            print(f"[成功] {f.name} -> {out_file}")
        except Exception as exc:
            failed.append((f, str(exc)))
            print(f"[失败] {f.name}: {exc}")
            traceback.print_exc()

    lines = []
    if succeeded:
        lines.append(f"成功还原 {len(succeeded)} 份文件：")
        for f, out_f, rpt in succeeded:
            lines.append(f"  - {f.name}\n    成品：{out_f.name}\n    目录：{rpt.parent}")
        lines.append("")
        lines.append("【交付前请花 20 秒核对】")
        lines.append("1. 打开《*_还原校验报告.txt》确认无疑似残留代号；")
        lines.append("2. 用 Excel/WPS 打开成品表确认公式与数据无误。")
    if failed:
        if lines:
            lines.append("")
        lines.append(f"以下 {len(failed)} 个文件未能还原：")
        for f, reason in failed:
            lines.append(f"  - {f.name}：{reason}")

    if succeeded and os.environ.get("KIT_NO_GUI") != "1":
        try:
            os.startfile(str(succeeded[-1][2].parent))
        except Exception:
            pass

    show_message(
        "企业财务 · 还原完成" if not failed else "企业财务 · 还原结果",
        "\n".join(lines),
        is_error=(len(succeeded) == 0 and len(failed) > 0),
    )
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
