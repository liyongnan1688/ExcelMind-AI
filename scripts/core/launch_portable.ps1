# ExcelMind AI 便携式免安装启动器 (Portable Launcher)
# 自动检测当前 Excel 架构并挂载对应 XLL 启动，不修改注册表

$ErrorActionPreference = "Continue"

# 统一控制台输出编码为 UTF-8，防止在 Windows PowerShell 5.1 下输出中文字符乱码
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "           ExcelMind AI 原生插件 - 便携启动向导           " -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

# 1. 定位插件发布目录 (发行包为 core/ 的父目录；源码仓库为项目根目录/bin)
$parentDir = Split-Path -Parent $PSScriptRoot
if (Test-Path -LiteralPath (Join-Path $parentDir "LeeExcel64.xll")) {
    $releaseDir = $parentDir
} elseif (Test-Path -LiteralPath (Join-Path $PSScriptRoot "LeeExcel64.xll")) {
    $releaseDir = $PSScriptRoot
} else {
    $projectRoot = Split-Path -Parent $parentDir
    if (Test-Path -LiteralPath (Join-Path $projectRoot "bin\LeeExcel64.xll")) {
        $releaseDir = Join-Path $projectRoot "bin"
    } else {
        $releaseDir = $parentDir
    }
}

# 解除安全锁定
try {
    Get-ChildItem -LiteralPath $releaseDir -Recurse -File | Where-Object { $_.Extension -match '^\.(dll|xll|dna|html|js|css)$' } | ForEach-Object {
        Unblock-File -LiteralPath $_.FullName -ErrorAction SilentlyContinue
    }
} catch { }

# 2. 定位 Excel 并精确检测其架构 (32 位 vs 64 位)
function Find-ExcelPath {
    $regKeys = @(
        "HKLM:\Software\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
        "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
        "HKCU:\Software\Microsoft\Windows\CurrentVersion\App Paths\excel.exe"
    )
    foreach ($rk in $regKeys) {
        $reg = (Get-ItemProperty -LiteralPath $rk -ErrorAction SilentlyContinue).'(default)'
        if (![string]::IsNullOrWhiteSpace($reg)) {
            $cleanReg = $reg.Trim().Trim('"')
            if (Test-Path -LiteralPath $cleanReg) { return $cleanReg }
        }
    }

    $pf64 = $env:ProgramFiles
    $pf86 = ${env:ProgramFiles(x86)}
    $commonPaths = @()
    foreach ($pf in @($pf64, $pf86)) {
        if ([string]::IsNullOrWhiteSpace($pf)) { continue }
        $commonPaths += @(
            (Join-Path $pf "Microsoft Office\root\Office16\EXCEL.EXE"),
            (Join-Path $pf "Microsoft Office\Office16\EXCEL.EXE"),
            (Join-Path $pf "Microsoft Office\Office15\EXCEL.EXE"),
            (Join-Path $pf "Microsoft Office\Office14\EXCEL.EXE")
        )
    }
    foreach ($p in $commonPaths) {
        if (Test-Path -LiteralPath $p) { return $p }
    }
    return $null
}

function Get-ExeBitness($filePath) {
    if (![string]::IsNullOrEmpty($filePath) -and (Test-Path -LiteralPath $filePath)) {
        $stream = $null
        $reader = $null
        try {
            $stream = [System.IO.File]::OpenRead($filePath)
            $reader = New-Object System.IO.BinaryReader($stream)
            $mz = $reader.ReadUInt16()
            if ($mz -eq 0x5A4D) {
                $stream.Position = 0x3C
                $peOffset = $reader.ReadUInt32()
                $stream.Position = $peOffset
                $peSig = $reader.ReadUInt32()
                if ($peSig -eq 0x00004550) {
                    $machine = $reader.ReadUInt16()
                    if ($machine -eq 0x014c) { return 32 }
                    if ($machine -eq 0x8664) { return 64 }
                }
            }
        } catch { }
        finally {
            if ($reader -ne $null) { try { $reader.Dispose() } catch { } }
            if ($stream -ne $null) { try { $stream.Dispose() } catch { } }
        }
    }
    if ([Environment]::Is64BitOperatingSystem) { return 64 } else { return 32 }
}

$excelPath = Find-ExcelPath
if ([string]::IsNullOrEmpty($excelPath)) {
    Write-Host "[错误] 未能在本机找到可执行的 excel.exe，请确保系统已安装 Microsoft Excel！" -ForegroundColor Red
    exit 1
}

$bitness = Get-ExeBitness $excelPath
$targetXll = if ($bitness -eq 32) {
    Join-Path $releaseDir "LeeExcel.xll"
} else {
    Join-Path $releaseDir "LeeExcel64.xll"
}

if (!(Test-Path -LiteralPath $targetXll)) {
    Write-Host "[错误] 找不到对应的加载项文件: $targetXll" -ForegroundColor Red
    exit 1
}

Write-Host "检测到 Excel: $excelPath" -ForegroundColor DarkGray
Write-Host "匹配架构版本: $bitness 位" -ForegroundColor Green
Write-Host "正在启动 Excel 并挂载加载项: $targetXll ..." -ForegroundColor Cyan

try {
    Start-Process -FilePath $excelPath -ArgumentList "`"$targetXll`"" -ErrorAction Stop
    Write-Host "已发送启动指令！" -ForegroundColor Green
} catch {
    Write-Host "[错误] 启动 Excel 失败: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
