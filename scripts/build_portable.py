#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
跨平台免装便携包自动构建器（纯 Python 3 标准库 · 零第三方依赖）
================================================================
支持构建干净极简命名的跨平台发布包（均从 git 受控文件构建，严格排除密码本与缓存）：
1. windows   : Excel-Desensitize-Windows.zip（Windows 64位免装包，内嵌 Python 官方数字签名 3.12.10，~11 MB）
2. mac       : Excel-Desensitize-Mac.zip（主流苹果 M1–M4 免装包，内嵌独立 Python 3.12.16，~20 MB）
3. mac-intel : Excel-Desensitize-Mac-Intel.zip（老款 Intel 苹果免装包，内嵌独立 Python 3.12.16，~19 MB）
4. win-mac   : Excel-Desensitize-Win-Mac.zip（Win + Mac 双系统二合一免装包，适合微信/飞书本地一键分发，~30 MB）
5. source    : Excel-Desensitize-Source.zip（纯源码轻量包，~140 KB，需本机已装 Python 3.9–3.13）

默认 `--target release`（或 `all`）仅输出线上 Release 所需的 3 个极简免装包：
  Excel-Desensitize-Windows.zip / Excel-Desensitize-Mac.zip / Excel-Desensitize-Mac-Intel.zip

用法示例：
  python3 scripts/build_portable.py --target windows --out-dir dist
  python3 scripts/build_portable.py --target mac --out-dir dist
  python3 scripts/build_portable.py --target release --out-dir dist
  python3 scripts/build_portable.py --target win-mac --out-file ~/Desktop/表格脱敏工作台.zip
"""

from __future__ import annotations

import argparse
import hashlib
import os
import re
import shutil
import stat
import subprocess
import sys
import tarfile
import tempfile
import urllib.request
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_VERSION = "3.2"

# 兼容旧版 CLI 参数别名
TARGET_ALIASES: Dict[str, str] = {
    "windows": "windows",
    "win-portable": "windows",
    "mac": "mac",
    "mac-arm64-portable": "mac",
    "mac-intel": "mac-intel",
    "mac-x64-portable": "mac-intel",
    "win-mac": "win-mac",
    "source": "source",
}

OUTPUT_FILENAMES: Dict[str, str] = {
    "windows": "Excel-Desensitize-Windows.zip",
    "mac": "Excel-Desensitize-Mac.zip",
    "mac-intel": "Excel-Desensitize-Mac-Intel.zip",
    "win-mac": "Excel-Desensitize-Win-Mac.zip",
    "source": "Excel-Desensitize-Source.zip",
}

# 固定版本与官方 SHA-256 校验和，防止供应链篡改
RUNTIMES: Dict[str, Dict[str, str]] = {
    "windows": {
        "filename": "python-3.12.10-embed-amd64.zip",
        "url": "https://www.python.org/ftp/python/3.12.10/python-3.12.10-embed-amd64.zip",
        "sha256": "4acbed6dd1c744b0376e3b1cf57ce906f9dc9e95e68824584c8099a63025a3c3",
        "kind": "win_embed_zip",
    },
    "mac": {
        "filename": "cpython-3.12.16+20261215-aarch64-apple-darwin-install_only_stripped.tar.gz",
        "url": "https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.12.16%2B20261215-aarch64-apple-darwin-install_only_stripped.tar.gz",
        "sha256": "608715a9847420a9928bdf8d2fb8138b85fdd688880a5f957c25513160597255",
        "kind": "mac_pbs_targz",
    },
    "mac-intel": {
        "filename": "cpython-3.12.16+20261215-x86_64-apple-darwin-install_only_stripped.tar.gz",
        "url": "https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.12.16%2B20261215-x86_64-apple-darwin-install_only_stripped.tar.gz",
        "sha256": "c6383b7e07bfda82bde259e716b1a66b57e794601bc883c4a60a14d5685fa995",
        "kind": "mac_pbs_targz",
    },
}

TARGET_RUNTIMES: Dict[str, List[str]] = {
    "windows": ["windows"],
    "mac": ["mac"],
    "mac-intel": ["mac-intel"],
    "win-mac": ["windows", "mac"],
    "source": [],
}

FORBIDDEN_NAME_PARTS = (
    "脱敏映射表.xlsx",
    "本地还原密钥库_绝不上传.json",
    "__pycache__",
    ".DS_Store",
    "_workbench_outputs",
    "_workbench_backups",
)

LEAK_PATTERNS = [
    (r"gho_[A-Za-z0-9]+|sk-[A-Za-z0-9]{20,}", "密钥令牌"),
]


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def download_verified(url: str, dst: Path, expected_sha256: str) -> Path:
    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists():
        actual = sha256_file(dst)
        if actual.lower() == expected_sha256.lower():
            print(f"[缓存命中] {dst.name} (SHA-256 校验通过)")
            return dst
        print(f"[缓存失效] {dst.name} 校验和不符，重新下载...")
        dst.unlink()

    print(f"[正在下载] {url}")
    tmp = dst.with_suffix(dst.suffix + ".part")
    req = urllib.request.Request(url, headers={"User-Agent": "excel-desensitize-workbench-builder/3.2"})
    with urllib.request.urlopen(req, timeout=180) as resp, tmp.open("wb") as out:
        shutil.copyfileobj(resp, out, length=1024 * 256)
    actual = sha256_file(tmp)
    if actual.lower() != expected_sha256.lower():
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"SHA-256 校验失败：{dst.name}\n  期望: {expected_sha256}\n  实际: {actual}")
    os.replace(str(tmp), str(dst))
    print(f"[下载完成] {dst.name} ({dst.stat().st_size:,} 字节，SHA-256 校验通过)")
    return dst


def get_tracked_repo_files(repo_root: Path) -> List[str]:
    raw = subprocess.check_output(["git", "-C", str(repo_root), "ls-files", "-z"])
    paths = [p.decode("utf-8") for p in raw.split(b"\0") if p]
    clean: List[str] = []
    for rel in sorted(paths):
        if any(bad in rel for bad in FORBIDDEN_NAME_PARTS):
            raise RuntimeError(f"检测到禁止进入发布包的文件：{rel}")
        if rel.endswith(".pyc") or ".bak" in Path(rel).name:
            raise RuntimeError(f"检测到禁止进入发布包的临时文件：{rel}")
        clean.append(rel)
    return clean


def _write_repo_files_to_zip(zf: zipfile.ZipFile, repo_root: Path, tracked: List[str]) -> None:
    for rel in tracked:
        full = repo_root / rel
        raw = full.read_bytes()
        # 严格保证 Windows 脚本为 CRLF、macOS 脚本为 LF + 可执行位
        if full.suffix.lower() in (".bat", ".ps1"):
            raw = raw.decode("utf-8").replace("\r\n", "\n").replace("\n", "\r\n").encode("utf-8")
        elif full.suffix.lower() == ".command":
            raw = raw.decode("utf-8").replace("\r\n", "\n").encode("utf-8")

        zi = zipfile.ZipInfo(rel)
        zi.compress_type = zipfile.ZIP_DEFLATED
        zi.create_system = 3  # Unix 权限位
        mode = stat.S_IMODE(full.stat().st_mode)
        if full.suffix.lower() == ".command":
            mode = 0o755
        zi.external_attr = (stat.S_IFREG | mode) << 16
        zf.writestr(zi, raw)


def _embed_win_python(zf: zipfile.ZipFile, embed_zip_path: Path) -> None:
    """将官方 Windows Embeddable Python 注入 runtime/python-win/，并配置 ._pth 相对路径。"""
    prefix = "runtime/python-win/"
    with zipfile.ZipFile(embed_zip_path, "r") as ez:
        for info in ez.infolist():
            if info.is_dir():
                continue
            data = ez.read(info.filename)
            if info.filename.endswith("._pth"):
                txt = data.decode("utf-8").replace("\r\n", "\n")
                additions = ["../..", "../../scripts"]
                lines = [ln for ln in txt.splitlines()]
                for add in additions:
                    win_rel = add.replace("/", "\\")
                    if win_rel not in lines:
                        lines.append(win_rel)
                data = ("\r\n".join(lines) + "\r\n").encode("utf-8")
            zi = zipfile.ZipInfo(prefix + info.filename)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.create_system = 3
            zi.external_attr = (stat.S_IFREG | 0o644) << 16
            zf.writestr(zi, data)


def _embed_mac_python(zf: zipfile.ZipFile, pbs_targz_path: Path) -> None:
    """将 python-build-standalone 精简版注入 runtime/python-mac/，保留 POSIX 权限与符号链接。"""
    prefix = "runtime/python-mac/"
    skip_prefixes = (
        "python/include/",
        "python/share/",
        "python/lib/pkgconfig/",
        "python/lib/python3.12/test/",
        "python/lib/python3.12/idlelib/",
        "python/lib/python3.12/turtledemo/",
        "python/lib/python3.12/ensurepip/",
        "python/lib/python3.12/venv/",
    )

    with tarfile.open(pbs_targz_path, "r:gz") as tf:
        for member in tf.getmembers():
            name = member.name.lstrip("./")
            if not name.startswith("python/"):
                continue
            if any(name.startswith(sp) for sp in skip_prefixes):
                continue
            rel = name[len("python/"):]
            if not rel:
                continue
            arcname = prefix + rel

            if member.isdir():
                continue
            if member.issym():
                zi = zipfile.ZipInfo(arcname)
                zi.create_system = 3
                zi.compress_type = zipfile.ZIP_STORED
                zi.external_attr = (stat.S_IFLNK | 0o777) << 16
                zf.writestr(zi, member.linkname.encode("utf-8"))
            elif member.isreg():
                fobj = tf.extractfile(member)
                if fobj is None:
                    continue
                data = fobj.read()
                zi = zipfile.ZipInfo(arcname)
                zi.create_system = 3
                zi.compress_type = zipfile.ZIP_DEFLATED
                mode = (member.mode & 0o777) or 0o644
                zi.external_attr = (stat.S_IFREG | mode) << 16
                zf.writestr(zi, data)


def audit_release_zip(zip_path: Path) -> Tuple[int, str]:
    with zipfile.ZipFile(zip_path, "r") as zf:
        bad = zf.testzip()
        if bad is not None:
            raise RuntimeError(f"压缩包损坏成员：{bad}")
        count = len(zf.infolist())
        for info in zf.infolist():
            name = info.filename
            if name.startswith("runtime/"):
                continue
            if any(forb in name for forb in FORBIDDEN_NAME_PARTS):
                raise RuntimeError(f"发布包审计失败：发现违禁文件 {name}")
            data = zf.read(name)
            if name.endswith(".bat") or name.endswith(".ps1"):
                if data.count(b"\n") != data.count(b"\r\n"):
                    raise RuntimeError(f"发布包审计失败：{name} 非 CRLF 换行")
            if name.endswith(".command"):
                if b"\r\n" in data:
                    raise RuntimeError(f"发布包审计失败：{name} 包含 CRLF 换行")
                perm = (info.external_attr >> 16) & 0o777
                if not (perm & 0o111):
                    raise RuntimeError(f"发布包审计失败：{name} 缺少可执行权限")
            if Path(name).suffix.lower() in (".py", ".html", ".md", ".json", ".bat", ".ps1", ".command", ".txt", ".yml", ".yaml", ".spec"):
                txt = data.decode("utf-8", errors="ignore")
                for rx, desc in LEAK_PATTERNS:
                    if re.search(rx, txt):
                        raise RuntimeError(f"发布包审计失败：{name} 命中敏感模式（{desc}）")
    return count, sha256_file(zip_path)


def build_target(target: str, out_dir: Path, cache_dir: Path, out_file: Optional[Path] = None) -> Path:
    canonical = TARGET_ALIASES[target]
    tracked = get_tracked_repo_files(REPO_ROOT)

    if out_file is not None:
        zip_path = out_file
        zip_path.parent.mkdir(parents=True, exist_ok=True)
    else:
        out_dir.mkdir(parents=True, exist_ok=True)
        zip_path = out_dir / OUTPUT_FILENAMES[canonical]

    if zip_path.exists():
        zip_path.unlink()

    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        _write_repo_files_to_zip(zf, REPO_ROOT, tracked)
        for rt_key in TARGET_RUNTIMES[canonical]:
            meta = RUNTIMES[rt_key]
            rt_file = download_verified(meta["url"], cache_dir / meta["filename"], meta["sha256"])
            if meta["kind"] == "win_embed_zip":
                _embed_win_python(zf, rt_file)
            elif meta["kind"] == "mac_pbs_targz":
                _embed_mac_python(zf, rt_file)

    count, digest = audit_release_zip(zip_path)
    print(f"[PASS] {zip_path.name} | {zip_path.stat().st_size:,} B | {count} 个成员 | SHA-256: {digest}")
    return zip_path


def main() -> int:
    parser = argparse.ArgumentParser(description="跨平台免装便携包构建脚本（纯 Python 3 标准库）")
    parser.add_argument(
        "--target",
        choices=[
            "windows",
            "mac",
            "mac-intel",
            "win-mac",
            "source",
            "release",
            "all",
            "win-portable",
            "mac-arm64-portable",
            "mac-x64-portable",
        ],
        default="release",
        help="构建目标（默认 release：构建 Windows / Mac / Mac-Intel 三个极简免装包）",
    )
    parser.add_argument("--version", default=DEFAULT_VERSION, help=f"发布版本号（默认 {DEFAULT_VERSION}）")
    parser.add_argument("--out-dir", default=str(REPO_ROOT / "dist"), help="输出目录（默认 dist/）")
    parser.add_argument("--out-file", default="", help="单目标构建时可选指定完整输出 zip 路径（例如 ~/Desktop/表格脱敏工作台.zip）")
    parser.add_argument(
        "--cache-dir",
        default=str(Path(tempfile.gettempdir()) / "edw_runtime_cache"),
        help="官方便携运行时下载缓存目录",
    )
    args = parser.parse_args()

    out_dir = Path(args.out_dir).expanduser().resolve()
    cache_dir = Path(args.cache_dir).expanduser().resolve()
    out_file = Path(args.out_file).expanduser().resolve() if args.out_file else None

    if args.target in ("release", "all"):
        if out_file is not None:
            raise SystemExit("--out-file 仅适用于单个构建目标，不能与 --target release/all 同时使用")
        targets = ["windows", "mac", "mac-intel"]
    else:
        targets = [args.target]

    for t in targets:
        build_target(t, out_dir, cache_dir, out_file=out_file)
    return 0


if __name__ == "__main__":
    sys.exit(main())
