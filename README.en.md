# Excel Desensitize Workbench v3.2

**[简体中文](README.md) | English**

> **Local-first, zero-dependency, reversible `.xlsx` desensitization & exact-decimal amount scaling workbench for enterprise LLM workflows (ChatGPT, Claude, DeepSeek, Copilot).**
> **Preserves Excel floating drawings, WPS `DISPIMG` embedded images, and live formulas — 100% offline on `127.0.0.1`, ready to run out of the box.**

<p align="center">
  <img src="docs/workbench-hero.png" alt="Excel Desensitize Workbench v3.2 Live Interface" width="880" />
</p>
<p align="center"><sub>▲ Live browser workbench running offline on 127.0.0.1 (includes a 10-second isolated sandbox demo)</sub></p>

---

## Why Excel Desensitize Workbench?

Finance, procurement, sales, and HR teams want to analyze real spreadsheets with cloud LLMs, but face three blockers:
1. **Data Leakage Risks**: Spreadsheets contain real client/vendor names, tax IDs, e-invoice numbers, bank accounts, phone numbers, and confidential pricing/revenue figures.
2. **Broken Formatting & Lost Images**: Tools built on community `SheetJS` or naive `openpyxl` round-trips frequently strip **WPS `DISPIMG` cell images, floating product drawings, shared formulas, and merged-header styles**. Plain-text anonymizers cannot export or restore native `.xlsx` files.
3. **Deployment Friction**: Non-technical business users cannot install Python, run `pip install` behind corporate firewalls, or deal with unsigned single-file `.exe` false positives.

**Excel Desensitize Workbench solves all three with a pure Python 3 standard-library OOXML engine and an 11 MB Windows portable bundle embedding the official digitally-signed Python runtime.**

---

## Key Capabilities in v3.2

1. **Zero-Config Out-of-the-Box & Portable Double-Click Launch**
   - **No Python installation or pre-built dictionary required**: All 4 department presets (*Finance, Procurement/BOM, Sales/Channel, HR/Admin*) default to reversible tokens + automatic entity discovery (`KH-001`, `GYS-001`, `JXS-001`, `GR-001`), initializing your local codebook on the very first drag-and-drop.
   - **10-Second Isolated Sandbox Demo**: Click *"10s Demo Trial"* in the Web UI to test outbound desensitization + `×0.625` amount scaling and inbound zero-error restoration without touching your real local codebook.
2. **Native OOXML Image & Formula Preservation**
   - Preserves both standard Excel floating drawings (`xl/drawings/drawing*.xml`, recalculating `<a:off y>` EMU coordinates on row filtering/splitting) and WPS `DISPIMG` (`xl/cellimages.xml`) embedded images.
   - Expands shared formulas safely and **automatically updates string criteria inside AI-authored formulas** (e.g., `SUMIF(B:B, "KH-001", G:G)`) and worksheet tab names upon restoration.
3. **Zero-Rounding-Error Reversible Amount Scaling**
   - Uses exact-decimal reciprocal factors (`0.25`, `0.32`, `0.4`, `0.5`, `0.625`, `0.64`, `0.8` — whose reciprocals `1/k` are finite terminating decimals) with `decimal.Decimal`.
   - Parses `xl/styles.xml` to exempt percentage (`%`) and date cells, scaling **only source constant amount columns** while leaving `=Price*Qty`, `=SUM(...)`, and gross-margin formulas intact — preserving all financial ratios for LLM analysis and restoring original figures with **0.00 cent rounding drift**.
4. **Two-Tier Fuzzy Token Restoration for LLM Rewrites**
   - Automatically recovers tokens altered by LLMs in Markdown reports or new sheets: dropped/changed hyphens (`KH001`, `kh_001`, `KH 001`), full-width brackets (`【备注：BZ0001】`), case shifts, and unambiguous leading-zero shorthand (`KH-1` -> `KH-001`), while flagging ambiguous or unmapped codes in red.
5. **Deep OOXML Blind-Spot Coverage**
   - Bidirectional desensitization and restoration across **worksheet tab names** (+ cross-sheet formula references), **DrawingML shape/textbox text** (`<a:t>`), **external hyperlink targets in `.rels`** (`mailto:` & percent-encoded URLs), **Excel Table headers** (`xl/tables/table*.xml`), **print headers/footers**, and **float/scientific-notation numeric IDs/phones** (`13800138000.0` -> `TEL-0001` with no `.0` residue).

---

## Quick Start

### Option A: Zero-Setup Portable Package (Recommended for Business Users)
Download directly below (or from **[Releases](../../releases/latest)**), unzip to any local folder, and double-click:
- **Windows (Win10 / Win11)**: **[`Excel-Desensitize-Windows.zip`](../../releases/latest/download/Excel-Desensitize-Windows.zip)** (~11 MB, embeds official signed Python 3.12) → double-click `【推荐】双击启动本地脱敏工作台.bat`
- **Mac (Apple Silicon M1–M4)**: **[`Excel-Desensitize-Mac.zip`](../../releases/latest/download/Excel-Desensitize-Mac.zip)** (~20 MB) → double-click `【Mac双击启动】本地脱敏工作台.command`
- **Mac (Older Intel Macs)**: **[`Excel-Desensitize-Mac-Intel.zip`](../../releases/latest/download/Excel-Desensitize-Mac-Intel.zip)** (~19 MB) → double-click `【Mac双击启动】本地脱敏工作台.command`

Your browser opens `http://127.0.0.1:18920` — works completely offline.

### Option B: Source / CLI (Python 3.9–3.13 Standard Library Only, Zero `pip install`)

```bash
# Launch local Web Workbench (binds strictly to 127.0.0.1)
python3 scripts/workbench_server.py

# CLI Outbound Desensitization + Exact-Decimal Amount Scaling
python3 scripts/excel_desensitize.py "input.xlsx" --config presets/finance.json --scale-amounts --scale-factor 0.625

# CLI Inbound Restoration (.xlsx / .md / .txt / .csv)
python3 scripts/excel_desensitize.py "ai_result.xlsx" --restore
python3 scripts/excel_desensitize.py "ai_report.md" --restore --restore-text-amounts

# Run Synthetic E2E Test Suite
python3 -B -m unittest discover -s tests -v
```

---

## Security Boundary

- **Zero External Dependencies & Zero External CDNs**: Pure Python standard library backend + self-contained single-file HTML/CSS/JS frontend.
- **Strict Loopback Binding**: Listens exclusively on `127.0.0.1`.
- **Local Codebook Isolation**: `脱敏映射表.xlsx` and `本地还原密钥库_绝不上传.json` never leave your machine and are hard-blocked by `.gitignore` and `scripts/build_portable.py`, with anti-shoulder-surfing masking enabled by default in the UI.

---

## Buy Me a Coffee (Optional Tip)

This project is permanently free and open-source under the **MIT License**. If it saves your team hours of manual spreadsheet anonymization and reconciliation, feel free to scan via WeChat Pay (`¥ 5.2` / `¥ 52` / `¥ 520`):

<p align="center">
  <img src="docs/sponsor-card.png" alt="WeChat Pay Appreciation QR (5.2 / 52 / 520 RMB)" width="720" />
</p>

---

## License

Released under the **[MIT License](LICENSE)**.

