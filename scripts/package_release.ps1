# ExcelMind AI 跨机器发布包全自动打包流水线
# 职责：编译前端与后端、组织双架构依赖、生成安装卸载套件、打包为独立 ZIP

param(
    [string]$Version = "v1.3.6"
)

$ErrorActionPreference = "Stop"

# 统一控制台输出编码为 UTF-8，防止在 Windows PowerShell 5.1 下输出中文字符乱码
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$projectRoot = Split-Path -Parent $PSScriptRoot

$versionPattern = '^v\d+\.\d+\.\d+(?:-[0-9A-Za-z]+(?:[.-][0-9A-Za-z]+)*)?$'
if ($Version -notmatch $versionPattern) {
    throw "Invalid version format: $Version. Expected strict SemVer starting with v."
}

function Assert-SafeChildPath([string]$CandidatePath, [string]$RootPath) {
    $rootFull = [IO.Path]::GetFullPath($RootPath).TrimEnd([IO.Path]::DirectorySeparatorChar) + [IO.Path]::DirectorySeparatorChar
    $candidateFull = [IO.Path]::GetFullPath($CandidatePath)
    if (-not $candidateFull.StartsWith($rootFull, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing path outside allowed root: $candidateFull"
    }
    return $candidateFull
}


Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "         ExcelMind AI 跨平台/跨版本 发布包自动化打包流水线      " -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "版本: $Version"
Write-Host "项目根路径: $projectRoot"

# 1. 确保输出目录安全隔离 (.artifacts/ 规范)
$artifactsDir = Join-Path $projectRoot ".artifacts"
$releaseDir = Join-Path $artifactsDir "release"
$tmpStageDir = Join-Path $artifactsDir "tmp\pack_stage_$(Get-Date -Format 'yyyyMMdd_HHmmss')"

if (!(Test-Path $releaseDir)) {
    New-Item -ItemType Directory -Path $releaseDir -Force | Out-Null
}
if (Test-Path $tmpStageDir) {
    Remove-Item -Path $tmpStageDir -Recurse -Force
}
New-Item -ItemType Directory -Path $tmpStageDir -Force | Out-Null

$packRoot = Join-Path $tmpStageDir "ExcelMind_AI_Release"
New-Item -ItemType Directory -Path $packRoot -Force | Out-Null

# 2. 构建前端生产包 (Svelte 5 + Vite 6)
Write-Host "`n[1/5] 正在构建前端生产包 (pnpm run build)..." -ForegroundColor Yellow
$webDir = Join-Path $projectRoot "web"
$pnpmCmd = Get-Command pnpm -ErrorAction SilentlyContinue
Push-Location $webDir
try {
    if (!$pnpmCmd) {
        Write-Host "      未找到 pnpm 命令，尝试使用 npm..." -ForegroundColor DarkGray
        if (!(Test-Path "node_modules")) {
            Write-Host "      正在安装前端依赖 (npm install)..." -ForegroundColor Yellow
            npm install
            if ($LASTEXITCODE -ne 0) {
                throw "前端依赖安装失败 (npm install)，退出码: $LASTEXITCODE"
            }
        }
        npm run build
        if ($LASTEXITCODE -ne 0) {
            throw "前端生产构建失败 (npm run build)，退出码: $LASTEXITCODE"
        }
    } else {
        if (!(Test-Path "node_modules")) {
            Write-Host "      正在安装前端依赖 (pnpm install)..." -ForegroundColor Yellow
            pnpm install
            if ($LASTEXITCODE -ne 0) {
                throw "前端依赖安装失败 (pnpm install)，退出码: $LASTEXITCODE"
            }
        }
        pnpm run build
        if ($LASTEXITCODE -ne 0) {
            throw "前端生产构建失败 (pnpm run build)，退出码: $LASTEXITCODE"
        }
    }
} finally {
    Pop-Location
}

$frontendDist = Join-Path $projectRoot "bin\dist"
if (!(Test-Path (Join-Path $frontendDist "index.html"))) {
    throw "前端打包失败：未在 bin\dist 中找到 index.html"
}
Write-Host "      前端生产包就绪: $frontendDist" -ForegroundColor Green

# 3. 编译 C# 插件主程序集 (LeeExcel.dll - Any CPU)
Write-Host "`n[2/5] 正在使用系统 .NET 编译 C# 核心库 (Any CPU)..." -ForegroundColor Yellow
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (!(Test-Path $csc)) {
    throw "未找到系统 csc.exe 编译器: $csc"
}

$binDir = Join-Path $projectRoot "bin"
$dllOut = Join-Path $binDir "LeeExcel.dll"

if ($Version -notmatch '^v(\d+\.\d+\.\d+)') {
    throw "无法从发布版本提取程序集版本: $Version"
}
$numericVersion = $Matches[1]
$buildCommit = "Unknown"
$gitCommit = & git -C $projectRoot rev-parse --short HEAD 2>$null
if ($LASTEXITCODE -eq 0 -and -not [string]::IsNullOrWhiteSpace($gitCommit)) {
    $buildCommit = $gitCommit.Trim()
}
$buildMetadataDir = Join-Path $projectRoot (".artifacts\tmp\build_metadata_" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $buildMetadataDir | Out-Null
$buildMetadataSource = Join-Path $buildMetadataDir "BuildMetadata.cs"
$buildMetadataText = @(
    'using System.Reflection;'
    ('[assembly: AssemblyVersion("{0}")]' -f "$numericVersion.0")
    ('[assembly: AssemblyFileVersion("{0}")]' -f "$numericVersion.0")
    ('[assembly: AssemblyInformationalVersion("{0}")]' -f $Version)
    ('[assembly: AssemblyMetadata("Commit", "{0}")]' -f $buildCommit)
) -join "`r`n"
[IO.File]::WriteAllText($buildMetadataSource, $buildMetadataText, (New-Object Text.UTF8Encoding($false)))
$refs = @(
    "System.dll",
    "System.Core.dll",
    "System.Windows.Forms.dll",
    "System.Drawing.dll",
    "System.Security.dll",
    "System.Net.Http.dll",
    "System.IO.Compression.dll",
    "System.IO.Compression.FileSystem.dll",
    "Microsoft.CSharp.dll",
    (Resolve-Path (Join-Path $projectRoot "packages\ExcelDna.Integration.1.9.0\lib\net462\ExcelDna.Integration.dll")).Path,
    (Resolve-Path (Join-Path $projectRoot "packages\Microsoft.Web.WebView2.1.0.4191.47\lib\net462\Microsoft.Web.WebView2.Core.dll")).Path,
    (Resolve-Path (Join-Path $projectRoot "packages\Microsoft.Web.WebView2.1.0.4191.47\lib\net462\Microsoft.Web.WebView2.WinForms.dll")).Path
)
$refArgs = $refs | ForEach-Object { "/r:$_" }
$sources = @((Get-ChildItem -Path (Join-Path $projectRoot "src\*.cs") | Select-Object -ExpandProperty FullName)) + @($buildMetadataSource)

$cscArgs = @("/nologo", "/target:library", "/out:$dllOut")
$cscArgs += $refArgs
$cscArgs += $sources
& $csc @cscArgs
if ($LASTEXITCODE -ne 0) {
    throw "C# 编译失败，退出码: $LASTEXITCODE"
}
Write-Host "      编译成功: $dllOut" -ForegroundColor Green

# 4. 组装双架构发布包目录树
Write-Host "`n[3/5] 正在组织 32位与64位 双架构依赖文件..." -ForegroundColor Yellow

# 基础文件
Copy-Item $dllOut (Join-Path $packRoot "LeeExcel.dll") -Force
Copy-Item (Join-Path $projectRoot "packages\ExcelDna.Integration.1.9.0\lib\net462\ExcelDna.Integration.dll") (Join-Path $packRoot "ExcelDna.Integration.dll") -Force
Copy-Item (Join-Path $projectRoot "packages\Microsoft.Web.WebView2.1.0.4191.47\lib\net462\Microsoft.Web.WebView2.Core.dll") (Join-Path $packRoot "Microsoft.Web.WebView2.Core.dll") -Force
Copy-Item (Join-Path $projectRoot "packages\Microsoft.Web.WebView2.1.0.4191.47\lib\net462\Microsoft.Web.WebView2.WinForms.dll") (Join-Path $packRoot "Microsoft.Web.WebView2.WinForms.dll") -Force

# 32位与64位 XLL
Copy-Item (Join-Path $projectRoot "packages\ExcelDna.AddIn.1.9.0\tools\net462\ExcelDna.xll") (Join-Path $packRoot "LeeExcel.xll") -Force
Copy-Item (Join-Path $projectRoot "packages\ExcelDna.AddIn.1.9.0\tools\net462\ExcelDna64.xll") (Join-Path $packRoot "LeeExcel64.xll") -Force

# DNA 配置
Copy-Item (Join-Path $projectRoot "LeeExcel.dna") (Join-Path $packRoot "LeeExcel.dna") -Force
Copy-Item (Join-Path $projectRoot "LeeExcel64.dna") (Join-Path $packRoot "LeeExcel64.dna") -Force

# WebView2Loader 原生运行库 (win-x64 与 win-x86)
$x64LoaderDir = Join-Path $packRoot "runtimes\win-x64\native"
$x86LoaderDir = Join-Path $packRoot "runtimes\win-x86\native"
New-Item -ItemType Directory -Path $x64LoaderDir -Force | Out-Null
New-Item -ItemType Directory -Path $x86LoaderDir -Force | Out-Null

Copy-Item (Join-Path $projectRoot "packages\Microsoft.Web.WebView2.1.0.4191.47\runtimes\win-x64\native\WebView2Loader.dll") (Join-Path $x64LoaderDir "WebView2Loader.dll") -Force
Copy-Item (Join-Path $projectRoot "packages\Microsoft.Web.WebView2.1.0.4191.47\runtimes\win-x86\native\WebView2Loader.dll") (Join-Path $x86LoaderDir "WebView2Loader.dll") -Force
# 根目录兜底默认放置 64 位 Loader
Copy-Item (Join-Path $x64LoaderDir "WebView2Loader.dll") (Join-Path $packRoot "WebView2Loader.dll") -Force

# 前端 dist
$distTarget = Join-Path $packRoot "dist"
Copy-Item -Path $frontendDist -Destination $distTarget -Recurse -Force

# 引导批处理脚本
Copy-Item -LiteralPath (Join-Path $projectRoot "scripts\core\bat_templates\install.bat") -Destination (Join-Path $packRoot "安装插件(开启常驻).bat") -Force
Copy-Item -LiteralPath (Join-Path $projectRoot "scripts\core\bat_templates\uninstall.bat") -Destination (Join-Path $packRoot "卸载插件.bat") -Force
Copy-Item -LiteralPath (Join-Path $projectRoot "scripts\core\bat_templates\portable.bat") -Destination (Join-Path $packRoot "免安装启动.bat") -Force

# 核心脚本引擎目录 core/
$coreTarget = Join-Path $packRoot "core"
New-Item -ItemType Directory -Path $coreTarget -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $projectRoot "scripts\core\install_addin.ps1") -Destination (Join-Path $coreTarget "install_addin.ps1") -Force
Copy-Item -LiteralPath (Join-Path $projectRoot "scripts\core\uninstall_addin.ps1") -Destination (Join-Path $coreTarget "uninstall_addin.ps1") -Force
Copy-Item -LiteralPath (Join-Path $projectRoot "scripts\core\launch_portable.ps1") -Destination (Join-Path $coreTarget "launch_portable.ps1") -Force

# 文档与许可说明
$guideTxt = Join-Path $projectRoot "安装与使用说明(必读).txt"
if (Test-Path $guideTxt) {
    Copy-Item -LiteralPath $guideTxt -Destination (Join-Path $packRoot "安装与使用说明(必读).txt") -Force
}
Copy-Item -LiteralPath (Join-Path $projectRoot "INSTALL.md") -Destination (Join-Path $packRoot "INSTALL.md") -Force
Copy-Item -LiteralPath (Join-Path $projectRoot "docs\USER_GUIDE.md") -Destination (Join-Path $packRoot "USER_GUIDE.md") -Force
Copy-Item -LiteralPath (Join-Path $projectRoot "RELEASE_NOTES.md") -Destination (Join-Path $packRoot "RELEASE_NOTES.md") -Force
Copy-Item -LiteralPath (Join-Path $projectRoot "LICENSE.md") -Destination (Join-Path $packRoot "LICENSE.md") -Force
Copy-Item -LiteralPath (Join-Path $projectRoot "README.md") -Destination (Join-Path $packRoot "README.md") -Force

# 5. 生成发布包 SHA-256 校验清单 (checksums_sha256.txt)
Write-Host "`n[4/6] 正在计算并生成全文件 SHA-256 校验清单..." -ForegroundColor Yellow
$checksumFile = Join-Path $packRoot "checksums_sha256.txt"
$checksumLines = @(
    "# ExcelMind AI $Version SHA-256 Checksums",
    "# 构建状态: 未签名发布候选构建 (Unsigned Release Candidate)",
    "# 构建时间: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')",
    "# 包含范围: R0 至 R6 已实现功能 (不含 R7 远期评估)",
    "#"
)

Get-ChildItem -LiteralPath $packRoot -Recurse -File | ForEach-Object {
    if ($_.FullName -ne $checksumFile) {
        $hash = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash.ToLower()
        $relPath = $_.FullName.Substring($packRoot.Length).TrimStart('\').Replace('\', '/')
        $checksumLines += "$hash  $relPath"
    }
}
[IO.File]::WriteAllLines($checksumFile, [string[]]$checksumLines, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "      校验清单已生成（UTF-8 无 BOM）: $checksumFile" -ForegroundColor Green

# 6. 生成未压缩的发布候选目录
$rcTargetDir = Join-Path $releaseDir "ExcelMindAI-$Version"
Assert-SafeChildPath $rcTargetDir $releaseDir | Out-Null
if (Test-Path -LiteralPath $rcTargetDir) {
    Remove-Item -LiteralPath $rcTargetDir -Recurse -Force
}
Copy-Item -LiteralPath $packRoot -Destination $rcTargetDir -Recurse -Force
Write-Host "      发布候选目录已同步: $rcTargetDir" -ForegroundColor Green

# 7. 压缩为发布 ZIP 归档包
$zipName = "ExcelMindAI-${Version}.zip"
$zipPath = Join-Path $releaseDir $zipName
Assert-SafeChildPath $zipPath $releaseDir | Out-Null

Write-Host "`n[5/6] 正在打包压缩发布文件包: $zipName ..." -ForegroundColor Yellow
if (Test-Path -LiteralPath $zipPath) {
    Remove-Item -LiteralPath $zipPath -Force
}

$packChildren = @(Get-ChildItem -LiteralPath $packRoot | Select-Object -ExpandProperty FullName)
Compress-Archive -LiteralPath $packChildren -DestinationPath $zipPath -CompressionLevel Optimal

# 8. 清理临时暂存区
Remove-Item -LiteralPath $tmpStageDir -Recurse -Force

# 9. 校验产物与输出报告（同时产出标准 .zip.sha256）
$zipItem = Get-Item -LiteralPath $zipPath
$zipSizeMB = [math]::Round($zipItem.Length / 1MB, 2)
$zipHash = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash.ToLower()
$zipShaFile = "$zipPath.sha256"
[IO.File]::WriteAllText($zipShaFile, "$zipHash  $zipName`n", (New-Object System.Text.UTF8Encoding($false)))

# 10. 同步到项目根目录下直观可见的 release/ 目录 (避免 .artifacts 点目录被系统隐藏)
$visibleReleaseDir = Join-Path $projectRoot "release"
if (!(Test-Path -LiteralPath $visibleReleaseDir)) {
    New-Item -ItemType Directory -Path $visibleReleaseDir -Force | Out-Null
}
$visibleZipPath = Join-Path $visibleReleaseDir $zipName
Copy-Item -LiteralPath $zipPath -Destination $visibleZipPath -Force
Copy-Item -LiteralPath $zipShaFile -Destination "$visibleZipPath.sha256" -Force
$visibleTargetDir = Join-Path $visibleReleaseDir "ExcelMindAI-$Version"
Assert-SafeChildPath $visibleTargetDir $visibleReleaseDir | Out-Null
if (Test-Path $visibleTargetDir) {
    Remove-Item -Path $visibleTargetDir -Recurse -Force
}
Copy-Item -Path $rcTargetDir -Destination $visibleTargetDir -Recurse -Force

Write-Host "`n[6/6] 发布候选包组装成功！" -ForegroundColor Green
Write-Host "==========================================================" -ForegroundColor Green
Write-Host "根目录可见发布包: $visibleZipPath" -ForegroundColor Magenta
Write-Host "根目录可见文件夹: $visibleTargetDir" -ForegroundColor Magenta
Write-Host "内部归档路径:     $zipPath" -ForegroundColor Cyan
Write-Host "归档大小:         $zipSizeMB MB" -ForegroundColor Cyan
Write-Host "归档 SHA-256:     $zipHash" -ForegroundColor Cyan
Write-Host "构建声明:         未签名发布候选构建 (Unsigned Release Candidate)" -ForegroundColor Yellow
Write-Host "==========================================================" -ForegroundColor Green
