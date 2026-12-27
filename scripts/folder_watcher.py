#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
企业财务 · 中转站文件夹双向自动监控器（脱敏 + 还原，纯 Python 3 标准库）
==========================================================================
去程（发给 AI 前）：
  1_把原始财务表拖进这里 ──▶ 自动脱敏到 2_脱敏成品（可发AI），原文件归档到 3_已处理的原始表归档

回程（AI 做完表后还原）：
  4_把AI做完的表拖进这里（还原） ──▶ 自动把代号还原为真实名称/信息到 5_还原后的真实成品，
                                     AI原稿安全归档到 6_已还原的AI原稿归档（永不删除任何文件）
"""

from __future__ import annotations

import argparse
import datetime
import shutil
import sys
import tempfile
import time
import zipfile
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import excel_desensitize as engine  # noqa: E402

TEXT_RESTORE_EXTS = {".txt", ".md", ".csv"}


def now_str() -> str:
    return datetime.datetime.now().strftime("%H:%M:%S")


def ts_suffix() -> str:
    return datetime.datetime.now().strftime("%Y%m%d_%H%M%S")


def is_file_ready(path: Path, expect_zip: bool = True) -> bool:
    """确认文件已复制完成（.xlsx 同步校验 zip 完整性）"""
    try:
        s1 = path.stat().st_size
        if s1 == 0:
            return False
        time.sleep(0.5)
        if not path.exists():
            return False
        s2 = path.stat().st_size
        if s1 != s2:
            return False
        if expect_zip:
            with zipfile.ZipFile(path, "r") as z:
                z.namelist()
        return True
    except Exception:
        return False


def safe_move(src: Path, dst_dir: Path) -> Path:
    dst = dst_dir / src.name
    if dst.exists():
        dst = dst_dir / f"{src.stem}_{ts_suffix()}{src.suffix}"
    shutil.move(str(src), str(dst))
    return dst


def safe_copy(src: Path, dst_dir: Path, new_name: str) -> Path:
    dst = dst_dir / new_name
    if dst.exists():
        p = Path(new_name)
        dst = dst_dir / f"{p.stem}_{ts_suffix()}{p.suffix}"
    shutil.copy2(str(src), str(dst))
    return dst


def scan_desensitize_once(
    in_dir: Path,
    out_dir: Path,
    archive_dir: Path,
    cfg_path: Path,
    map_path: Path,
    vault_path: Path,
) -> int:
    processed = 0
    for f in sorted(in_dir.iterdir()):
        if not f.is_file():
            continue
        if f.name.startswith("~$") or f.name.startswith("错误提示_"):
            continue
        ext = f.suffix.lower()
        if ext == ".xls":
            err_file = in_dir / f"错误提示_{f.stem}.txt"
            if not err_file.exists():
                err_file.write_text(
                    f"[{now_str()}] 文件《{f.name}》是旧版 .xls 格式，请先在 Excel/WPS 中另存为 .xlsx 后再拖入本文件夹。\n",
                    encoding="utf-8",
                )
                print(f"[{now_str()}] [脱敏跳过] {f.name}（旧版 .xls，已写错误提示）")
            continue
        if ext != ".xlsx":
            continue

        if not is_file_ready(f, expect_zip=True):
            continue

        print(f"[{now_str()}] [发现新表 · 脱敏] 开始处理：{f.name}")
        cfg = engine.load_config(cfg_path)
        active_map = map_path if map_path.exists() else None

        try:
            with tempfile.TemporaryDirectory(prefix="kit_watch_") as tmp:
                tmp_out = Path(tmp) / "out"
                report_path = engine.process_workbook(
                    src_path=f,
                    cfg=cfg,
                    map_path=active_map,
                    out_dir=tmp_out,
                    sheet_index=1,
                    vault_path=vault_path,
                )
                for produced in sorted(tmp_out.glob("*.xlsx")):
                    final_xlsx = safe_copy(produced, out_dir, produced.name)
                    print(f"[{now_str()}]   -> 脱敏成品：{final_xlsx.name}")
                final_rpt = safe_copy(report_path, out_dir, f"{f.stem}_校验报告.txt")
                print(f"[{now_str()}]   -> 校验报告：{final_rpt.name}")

            archived = safe_move(f, archive_dir)
            print(f"[{now_str()}] [脱敏完成] 原表已安全归档至：{archived.name}\n")
            processed += 1
        except Exception as exc:
            err_file = in_dir / f"错误提示_{f.stem}.txt"
            err_file.write_text(f"[{now_str()}] 脱敏《{f.name}》失败：{exc}\n", encoding="utf-8")
            print(f"[{now_str()}] [脱敏失败] {f.name}: {exc}\n")

    return processed


def scan_restore_once(
    restore_in_dir: Path,
    restore_out_dir: Path,
    restore_archive_dir: Path,
    map_path: Path,
    vault_path: Path,
) -> int:
    processed = 0
    for f in sorted(restore_in_dir.iterdir()):
        if not f.is_file():
            continue
        if f.name.startswith("~$") or f.name.startswith("错误提示_"):
            continue
        ext = f.suffix.lower()
        if ext == ".xls":
            err_file = restore_in_dir / f"错误提示_{f.stem}.txt"
            if not err_file.exists():
                err_file.write_text(
                    f"[{now_str()}] 文件《{f.name}》是旧版 .xls 格式，请先在 Excel/WPS 中另存为 .xlsx 后再拖入 4 号还原文件夹。\n",
                    encoding="utf-8",
                )
                print(f"[{now_str()}] [还原跳过] {f.name}（旧版 .xls，已写错误提示）")
            continue
        if ext != ".xlsx" and ext not in TEXT_RESTORE_EXTS:
            continue

        if not is_file_ready(f, expect_zip=(ext == ".xlsx")):
            continue

        print(f"[{now_str()}] [发现成品 · 还原] 开始把代号换回真实信息：{f.name}")
        active_map = map_path if map_path.exists() else None
        active_vault = vault_path if vault_path.exists() else None

        try:
            with tempfile.TemporaryDirectory(prefix="kit_restore_") as tmp:
                tmp_out = Path(tmp) / "out"
                if ext == ".xlsx":
                    restored_file, report_path = engine.restore_workbook(
                        src_path=f,
                        out_dir=tmp_out,
                        map_path=active_map,
                        vault_path=active_vault,
                    )
                else:
                    restored_file, report_path = engine.restore_text_file(
                        src_path=f,
                        out_dir=tmp_out,
                        map_path=active_map,
                        vault_path=active_vault,
                    )
                final_out = safe_copy(restored_file, restore_out_dir, restored_file.name)
                final_rpt = safe_copy(report_path, restore_out_dir, report_path.name)
                print(f"[{now_str()}]   -> 还原成品：{final_out.name}")
                print(f"[{now_str()}]   -> 还原报告：{final_rpt.name}")

            archived = safe_move(f, restore_archive_dir)
            print(f"[{now_str()}] [还原完成] AI原稿已安全归档至：{archived.name}\n")
            processed += 1
        except Exception as exc:
            err_file = restore_in_dir / f"错误提示_{f.stem}.txt"
            err_file.write_text(f"[{now_str()}] 还原《{f.name}》失败：{exc}\n", encoding="utf-8")
            print(f"[{now_str()}] [还原失败] {f.name}: {exc}\n")

    return processed


def main() -> int:
    parser = argparse.ArgumentParser(description="企业财务 · 中转站文件夹双向自动监控器（脱敏 + 还原）")
    parser.add_argument(
        "--station",
        default=str(Path.home() / "Desktop" / "财务脱敏中转站"),
        help="中转站根目录路径（默认桌面 财务脱敏中转站）",
    )
    parser.add_argument("--once", action="store_true", help="仅扫描处理一轮后退出（用于测试）")
    parser.add_argument("--interval", type=float, default=2.0, help="轮询间隔（秒），默认 2.0")
    args = parser.parse_args()

    station = Path(args.station).expanduser().resolve()
    in_dir = station / "1_把原始财务表拖进这里"
    out_dir = station / "2_脱敏成品（可发AI）"
    archive_dir = station / "3_已处理的原始表归档"
    restore_in_dir = station / "4_把AI做完的表拖进这里（还原）"
    restore_out_dir = station / "5_还原后的真实成品"
    restore_archive_dir = station / "6_已还原的AI原稿归档"
    for d in (in_dir, out_dir, archive_dir, restore_in_dir, restore_out_dir, restore_archive_dir):
        d.mkdir(parents=True, exist_ok=True)

    cfg_path = BASE_DIR / "presets" / "finance.json"
    map_path = BASE_DIR / "脱敏映射表.xlsx"
    vault_path = BASE_DIR / "本地还原密钥库_绝不上传.json"

    print("========================================================")
    print("  企业财务 · 财务脱敏中转站（双向自动监控运行中）")
    print("========================================================")
    print("  【去程：发给 AI 前脱敏】")
    print(f"    1. 拖原始表进这里：{in_dir}")
    print(f"    2. 来这里取脱敏表：{out_dir}")
    print(f"    3. 原表归档处　　：{archive_dir}")
    print("  【回程：AI 做完后还原真实名称与信息】")
    print(f"    4. 拖AI成品进这里：{restore_in_dir}")
    print(f"    5. 来这里取真实表：{restore_out_dir}")
    print(f"    6. AI原稿归档处　：{restore_archive_dir}")
    print("  【本机密码本（严禁上传 AI）】")
    print(f"    代号映射表：{map_path}")
    print(f"    可逆密钥库：{vault_path}")
    print("--------------------------------------------------------")
    print("  保持本窗口开启即可：拖进 1 号自动脱敏，拖进 4 号自动还原。")
    print("  不需要时直接关闭本窗口即可。\n")

    if args.once:
        scan_desensitize_once(in_dir, out_dir, archive_dir, cfg_path, map_path, vault_path)
        scan_restore_once(restore_in_dir, restore_out_dir, restore_archive_dir, map_path, vault_path)
        return 0

    try:
        while True:
            scan_desensitize_once(in_dir, out_dir, archive_dir, cfg_path, map_path, vault_path)
            scan_restore_once(restore_in_dir, restore_out_dir, restore_archive_dir, map_path, vault_path)
            time.sleep(args.interval)
    except KeyboardInterrupt:
        print("\n已停止监控。")
        return 0


if __name__ == "__main__":
    sys.exit(main())
