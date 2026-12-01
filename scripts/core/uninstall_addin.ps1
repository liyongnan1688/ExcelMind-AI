param(
    [Parameter(Mandatory = $false)]
    [string]$RegistryRoot = "HKCU:\Software\Microsoft\Office",

    [Parameter(Mandatory = $false)]
    [switch]$DryRun
)

# ExcelMind AI 卸载与清理脚本
# 适用：Office 2010 / 2013 / 2016 / 2019 / 2021 / Microsoft 365

$ErrorActionPreference = "Continue"

# 统一控制台输出编码为 UTF-8，防止在 Windows PowerShell 5.1 下输出中文字符乱码
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "           ExcelMind AI 原生插件 - 卸载与清理向导           " -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

function Get-RegistryValueKindSafe($regPath, $propName) {
    try {
        $regKey = Get-Item -LiteralPath $regPath -ErrorAction Stop
        $kind = $regKey.GetValueKind($propName)
        switch ($kind) {
            ([Microsoft.Win32.RegistryValueKind]::ExpandString) { return "ExpandString" }
            default { return "String" }
        }
    } catch {
        return "String"
    }
}

function Get-OpenKeySortIndex($keyName) {
    if ($keyName -eq "OPEN") { return 0 }
    if ($keyName -match '^OPEN(\d+)$') { return [int]$Matches[1] }
    return 999999
}

$officeVersions = @("16.0", "15.0", "14.0")
$removedTotal = 0

foreach ($ver in $officeVersions) {
    $optionsPath = Join-Path $RegistryRoot "$ver\Excel\Options"
    if (Test-Path -LiteralPath $optionsPath) {
        $props = Get-ItemProperty -LiteralPath $optionsPath -ErrorAction SilentlyContinue
        $openKeys = @($props.PSObject.Properties | Where-Object { $_.Name -match "^OPEN\d*$" } | Sort-Object { Get-OpenKeySortIndex $_.Name })
        
        $cleanedItems = @()
        $targetNames = @()
        $foundTarget = $false

        foreach ($p in $openKeys) {
            $val = [string]$p.Value
            if ($val -like "*LeeExcel*" -or $val -like "*ExcelMind*") {
                $targetNames += $p.Name
                $removedTotal++
                $foundTarget = $true
                if ($DryRun) {
                    Write-Host "      [DryRun] 将从 Office $ver 移除加载项: $($p.Name) -> $val" -ForegroundColor Yellow
                } else {
                    Write-Host "      已从 Office $ver 移除加载项: $($p.Name) -> $val" -ForegroundColor Yellow
                }
            } else {
                $cleanedItems += [PSCustomObject]@{
                    OriginalName = $p.Name
                    Value = $val
                    ValueKind = Get-RegistryValueKindSafe $optionsPath $p.Name
                }
            }
        }

        # 安全紧凑重排：先按原 ValueKind 覆写目标槽位，最后再仅删除尾部多余旧槽位（防止中断导致其他第三方插件丢失）
        if ($foundTarget -and (-not $DryRun)) {
            $newNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            for ($i = 0; $i -lt $cleanedItems.Count; $i++) {
                $newName = if ($i -eq 0) { "OPEN" } else { "OPEN$i" }
                [void]$newNames.Add($newName)
                New-ItemProperty -LiteralPath $optionsPath -Name $newName -Value $cleanedItems[$i].Value -PropertyType $cleanedItems[$i].ValueKind -Force | Out-Null
            }

            foreach ($p in $openKeys) {
                if (-not $newNames.Contains($p.Name)) {
                    Remove-ItemProperty -LiteralPath $optionsPath -Name $p.Name -ErrorAction SilentlyContinue
                }
            }
            Write-Host "      已安全重构 Office $ver 剩余加载项序列索引（保留原始值类型）。" -ForegroundColor DarkGray
        }
    }
}

Write-Host "==========================================================" -ForegroundColor Green
if ($removedTotal -gt 0) {
    Write-Host "       ExcelMind AI 加载项已成功从系统注册表中完全注销！     " -ForegroundColor Green
} else {
    Write-Host "       未在系统中检测到残留的 ExcelMind AI 注册项。         " -ForegroundColor Green
}
Write-Host "==========================================================" -ForegroundColor Green
Write-Host "说明：卸载仅注销自启动项，不会影响您已保存的 Excel 工作簿。" -ForegroundColor Cyan
Write-Host ""
