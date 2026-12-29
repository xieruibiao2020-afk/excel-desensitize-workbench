# -*- mode: python ; coding: utf-8 -*-
"""
企业内网加白 / 代码签名场景专用 PyInstaller --onedir 打包配置
==============================================================
注意：
1. 强制采用 --onedir（文件夹模式），禁止改回 --onefile（单文件解压 %TEMP%\_MEI* 易被 360/Defender 查杀）；
2. 若无企业代码签名证书且 IT 未统一加白，优先使用 scripts/build_portable.py 生成的官方便携 Python 压缩包；
3. 本 spec 生成的 dist/LocalDesensitizeWorkbench/ 内含可执行主程序与 _internal/ 依赖，
   用户的《脱敏映射表.xlsx》与《本地还原密钥库_绝不上传.json》将保存在主程序同级目录（便于备份与迁移）。

构建命令（在仓库根目录执行）：
  pip install pyinstaller>=6.0
  pyinstaller --clean --noconfirm packaging/pyinstaller_workbench.spec
"""

from pathlib import Path

ROOT = Path(SPECPATH).resolve().parent

datas = [
    (str(ROOT / "web"), "web"),
    (str(ROOT / "presets"), "presets"),
    (str(ROOT / "脱敏映射表_模板.xlsx"), "."),
]

a = Analysis(
    [str(ROOT / "scripts" / "workbench_server.py")],
    pathex=[str(ROOT / "scripts")],
    binaries=[],
    datas=datas,
    hiddenimports=["excel_desensitize"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "tkinter",
        "_tkinter",
        "unittest",
        "pydoc",
        "doctest",
        "lib2to3",
        "test",
        "pip",
        "setuptools",
        "wheel",
    ],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="LocalDesensitizeWorkbench",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,  # 禁止 UPX 压缩壳，显著降低杀软启发式误报
    console=True,  # 保留轻量控制台以显示 127.0.0.1 监听地址与按 Ctrl+C 退出提示
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="LocalDesensitizeWorkbench",
)
