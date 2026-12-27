$ErrorActionPreference = 'Stop'
$toolDir = Split-Path -Parent $PSScriptRoot
$desktop = [Environment]::GetFolderPath('Desktop')
$station = Join-Path $desktop '财务脱敏中转站'

foreach ($d in @(
    (Join-Path $station '1_把原始财务表拖进这里'),
    (Join-Path $station '2_脱敏成品（可发AI）'),
    (Join-Path $station '3_已处理的原始表归档'),
    (Join-Path $station '4_把AI做完的表拖进这里（还原）'),
    (Join-Path $station '5_还原后的真实成品'),
    (Join-Path $station '6_已还原的AI原稿归档')
)) {
    New-Item -ItemType Directory -Path $d -Force | Out-Null
}

$tpl = Join-Path $toolDir '脱敏映射表_模板.xlsx'
$mapFile = Join-Path $toolDir '脱敏映射表.xlsx'
if ((Test-Path $tpl) -and (-not (Test-Path $mapFile))) {
    Copy-Item $tpl $mapFile
}

$shell = New-Object -ComObject WScript.Shell

$scWorkbenchDesk = $shell.CreateShortcut((Join-Path $desktop '【推荐】本地表格脱敏与还原工作台.lnk'))
$scWorkbenchDesk.TargetPath = Join-Path $toolDir '【推荐】双击启动本地脱敏工作台.bat'
$scWorkbenchDesk.WorkingDirectory = $toolDir
$scWorkbenchDesk.Save()

$scWorkbenchStation = $shell.CreateShortcut((Join-Path $station '0_【推荐】双击启动本地脱敏工作台.lnk'))
$scWorkbenchStation.TargetPath = Join-Path $toolDir '【推荐】双击启动本地脱敏工作台.bat'
$scWorkbenchStation.WorkingDirectory = $toolDir
$scWorkbenchStation.Save()

$scDesk = $shell.CreateShortcut((Join-Path $desktop '【财务脱敏】拖入或双击一键脱敏.lnk'))
$scDesk.TargetPath = Join-Path $toolDir '【方式1】双击或拖入表格一键脱敏.bat'
$scDesk.WorkingDirectory = $toolDir
$scDesk.Save()

$scWatch = $shell.CreateShortcut((Join-Path $station '0_双击启动自动脱敏监控.lnk'))
$scWatch.TargetPath = Join-Path $toolDir '【方式2】启动中转站自动监控（双向脱敏+还原）.bat'
$scWatch.WorkingDirectory = $toolDir
$scWatch.Save()

$scRestore = $shell.CreateShortcut((Join-Path $station '0_双击或拖入表格一键还原.lnk'))
$scRestore.TargetPath = Join-Path $toolDir '【方式3】双击或拖入表格一键还原.bat'
$scRestore.WorkingDirectory = $toolDir
$scRestore.Save()

$scMap = $shell.CreateShortcut((Join-Path $station '0_编辑本地代号映射表.lnk'))
$scMap.TargetPath = $mapFile
$scMap.WorkingDirectory = $toolDir
$scMap.Save()

Write-Host "========================================================"
Write-Host "初始化完成！已在桌面创建本地工作台快捷方式与双向中转站："
Write-Host "1. 桌面快捷方式（推荐）：【推荐】本地表格脱敏与还原工作台"
Write-Host "2. 桌面快捷方式：【财务脱敏】拖入或双击一键脱敏"
Write-Host "3. 桌面文件夹：财务脱敏中转站（含工作台入口 + 1-3 去程脱敏 / 4-6 回程还原）"
Write-Host "========================================================"
