# DESIGN.md — 本地表格脱敏与还原工作台 v3.0 设计规范

本规范遵循一级强制标准（WCAG 2.2 AA + Apple HIG 44×44px 交互热区 + 零横向溢出）与企业工具克制实用美学，作为 `web/index.html` 的唯一视觉与交互设计真源。

## 1. 视觉定位与色彩系统（Light Professional Utility）

- 风格定位：清爽、克制、高信噪比的本地财务/企业数据处理工作台，**不使用花哨渐变或重度阴影**。
- 色彩 Token（全部满足 WCAG 2.2 AA 对比度：`正文 ≥ 4.5:1`，`UI 控件边界 ≥ 3:1`）：
  - 画布背景：`--bg-canvas: #F5F7FA`
  - 卡片表面：`--bg-surface: #FFFFFF`
  - 次级表面：`--bg-subtle: #EEF2F6`
  - 主边框：`--border-default: #CFD7E2`（相对白底对比度 > 1.4，控件边框使用 `--border-strong: #8A97A8` 满足 `≥ 3:1` 非文本对比度）
  - 主文字：`--text-primary: #111827`（对比度 17.7:1）
  - 次级文字：`--text-secondary: #475467`（对比度 7.5:1）
  - 弱提示文字：`--text-muted: #596577`（对比度 5.9:1）
  - 品牌操作主色：`--accent-primary: #1D4ED8` / Hover `#1E40AF`（白字对比度 6.7:1）
  - 成功语义：`--status-success: #047857` / 背景 `#ECFDF5` / 边框 `#6EE7B7`
  - 警告语义：`--status-warn: #B45309` / 背景 `#FFFBEB` / 边框 `#F59E0B`
  - 高危/残留报错：`--status-danger: #B91C1C` / 背景 `#FEF2F2` / 边框 `#F87171`

## 2. 间距、字号与排版阶梯（Carbon 4px/8px 体系）

- 间距变量：`--space-1: 4px`、`--space-2: 8px`、`--space-3: 12px`、`--space-4: 16px`、`--space-6: 24px`、`--space-8: 32px`。
- 组内间距（`8–12px`）严格小于组间间距（`24–32px`）。
- 数值与统计计数统一使用 `font-variant-numeric: tabular-nums`；代号、路径与报告正文使用系统等宽字体。
- 禁止使用任何外部 CDN 字体或图标库（全程断网离线可用）。

## 3. 交互热区与无障碍底线

- 所有可见独立交互控件（按钮、Tab、开关容器、输入框、下拉框）最小高度 `≥ 44px`（图标按钮 `≥ 44×44px`）。
- 相邻交互控件间距 `≥ 8px`。
- 全局保留高对比 `:focus-visible` 焦点环（`2px solid #1D4ED8`, `outline-offset: 2px`）。

## 4. 响应式布局断点

- Desktop 宽屏（`1440px`）：内容最大宽度 `1320px` 居中，脱敏/还原双栏网格（左上传与参数，右结果与质检）。
- Laptop 笔记本（`1280px`）：完整双栏工作台，无挤压与折行溢出。
- Tablet / 窄屏（`≤ 960px`，含 `768px` 验收视口）：平滑切换单栏堆叠，顶部安全状态条与模块 Tab 自动换行，保证 `scrollWidth <= innerWidth` 零横向溢出。
