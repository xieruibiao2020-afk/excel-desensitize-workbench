# 企业内部分发与免装环境打包指南（v3.2）

本文档面向企业 IT、部门负责人与运维同学，提供将「本地表格双向脱敏与还原工作台」分发给**零基础、未安装 Python 环境**同事的完整方案与选型清单。

---

## 一、分发路线选型（先看结论）

| 分发场景 | 推荐包型 | 压缩包体积 | 杀软/系统拦截风险 | 维护成本 |
|---|---|---|---|---|
| **Windows 财务/行政/采购同事（绝大多数场景）** | **官方便携 Python 内嵌包**<br>`Excel-Desensitize-Windows.zip` | 约 **11 MB** | **极低**（内置 Python 官方数字签名运行时，Defender / 360 / 火绒全绿放行） | **极低**（明文 `.py`/`.html`，改逻辑不重编译，CI 自动构建） |
| **macOS 零基础同事（无 Python 环境）** | **macOS 便携 Python 包**<br>`Excel-Desensitize-Mac.zip`（主流 M1–M4）<br>`Excel-Desensitize-Mac-Intel.zip`（老款 Intel） | 约 **19–20 MB** | 低（首次右键「打开」一次即可自动清除隔离属性，内置芯片架构自动兼容检测） | 低（支持 GitHub Actions 自动出包） |
| **微信 / 飞书本地单包跨系统直传** | **Win + Mac 二合一免装包**<br>`Excel-Desensitize-Win-Mac.zip`（本地可重命名为 `表格脱敏工作台.zip`） | 约 **30 MB** | 低 | **极低**（发包无需先问对方是什么电脑） |
| **公司 IT 统一加白或持有代码签名证书（需独立 `.exe`）** | **PyInstaller `--onedir` 包**<br>`packaging/pyinstaller_workbench.spec` | 约 **18–25 MB** | 中（**必须配合代码签名或 IT 杀软加白**；严禁改用 `--onefile`） | 中（每次发版需在 Win/Mac 分别编译并重新签名） |

---

## 二、方案 A：官方便携 Python 免装包（首选 · 一键构建）

无需安装任何第三方依赖，在仓库根目录直接运行纯标准库构建脚本：

```bash
# 仅打 Windows 64位免装便携包 -> dist/Excel-Desensitize-Windows.zip
python3 scripts/build_portable.py --target windows --out-dir dist

# 仅打 macOS Apple Silicon (M1–M4) 免装便携包 -> dist/Excel-Desensitize-Mac.zip
python3 scripts/build_portable.py --target mac --out-dir dist

# 仅打老款 macOS Intel 免装便携包 -> dist/Excel-Desensitize-Mac-Intel.zip
python3 scripts/build_portable.py --target mac-intel --out-dir dist

# 一次性构建线上 Release 所需的 3 个极简免装包
python3 scripts/build_portable.py --target release --out-dir dist

# 构建 Win + Mac 双系统二合一本地直传免装包
python3 scripts/build_portable.py --target win-mac --out-file ~/Desktop/表格脱敏工作台.zip
```

### 同事拿到便携包后怎么用
- **Windows**：解压到任意目录（如 `D:\表格脱敏工作台\`），直接双击 `【推荐】双击启动本地脱敏工作台.bat` 即可自动弹出浏览器工作台（启动脚本优先调用包内 `runtime\python-win\python.exe`，完全不依赖系统 Python，也不怕 `WindowsApps` 假占位）。
  - 说明：Windows Embeddable Python 不含 `tkinter`，但 v3.0/v3.1 本地 Web 工作台、文件夹双向监控、CLI 与拖入文件批处理均 100% 无需 `tkinter`；若同事误双击旧版 v2.0 弹窗脚本，程序也会自动平滑引导启动本地 Web 工作台。
- **macOS**：解压后按 `mac/首次运行去隔离说明.txt` 执行一次 `xattr -dr com.apple.quarantine <目录>`，随后直接双击 `mac/启动本地脱敏工作台.command`（优先调用 `runtime/python-mac/bin/python3`）。

---

## 三、方案 B：PyInstaller `--onedir` 独立程序（仅限企业 IT 加白或有签名证书）

当企业安全策略要求“不给员工暴露明文 `.py` 文件”或“必须分发标准 `.exe` 并在企业 EDR 统一放行”时，使用内置的 `packaging/pyinstaller_workbench.spec`。

### 1. 构建命令（在目标操作系统本机执行）
```bash
pip install "pyinstaller>=6.0"
pyinstaller --clean --noconfirm packaging/pyinstaller_workbench.spec
```
产物位于：`dist/LocalDesensitizeWorkbench/`（主程序 `LocalDesensitizeWorkbench.exe` 或 macOS `LocalDesensitizeWorkbench` + `_internal/` 目录）。

### 2. 防误报与工程设计要点（已在 `.spec` 中固化）
- **坚持 `--onedir`，严禁 `--onefile`**：避免运行时往 `%TEMP%\_MEI*` 解压触发 360 / Defender 启发式查杀，且启动速度快 3 倍；
- **关闭 UPX（`upx=False`）**：压缩壳极易被主流企业杀软标记为可疑加壳；
- **裁剪无用标准库**：已排除 `tkinter`、`unittest`、`pydoc`、`test` 等大模块，单端目录体积控制在约 18–25 MB；
- **密码本与程序分离**：运行后《脱敏映射表.xlsx》、《本地还原密钥库_绝不上传.json》与 `_workbench_backups/` 均保存在主程序同级目录，升级程序时只需覆盖程序文件即可，绝不覆盖用户密码本。

### 3. 企业 IT 签名与加白清单
- **Windows 代码签名**：推荐使用 OV/EV Authenticode 证书对 `LocalDesensitizeWorkbench.exe` 及 `_internal/*.dll` 进行 `signtool.exe sign /fd SHA256 /tr http://timestamp.digicert.com` 签名；若暂未购买证书，由企业 IT 将发布目录哈希或 `LocalDesensitizeWorkbench.exe` 的 SHA-256 加入 Defender / 360 企业版 / 火绒白名单。
- **macOS 公证（大范围对外 Mac 分发）**：使用 Apple Developer ID Application 证书执行 `codesign --deep --options runtime` 后，通过 `xcrun notarytool submit` 完成公证即可实现零 Gatekeeper 弹窗。

---

## 四、GitHub Actions 云端真机自动发版

仓库已内置 `.github/workflows/build-portable-release.yml`：
- 推送 `v*` 标签或手动在 Actions 页面点击 **Run workflow** 时，自动在云端 **`windows-latest`** 与 **`macos-latest`** 真机上完成：
  1. 构建对应平台的官方便携包（校验官方 SHA-256）；
  2. 解压便携包并**强制使用包内自带的便携 Python**（`runtime\python-win\python.exe` / `runtime/python-mac/bin/python3`）全量跑通 `tests/test_workbench_e2e.py`；
  3. 在 `windows-latest` 同步验证 PyInstaller `--onedir` 可正常打包并响应 `/api/health`；
  4. 自动上传干净发布包至对应 GitHub Release。
