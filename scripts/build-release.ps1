<#
.SYNOPSIS
    构建 VisioQuickExport-Setup-v<Version>.exe 单文件安装包（内嵌 VisioQuickExport.Addin.dll）。
.PARAMETER Version
    发布版本号，例如 1.0.0。
.PARAMETER OutputDir
    安装包输出目录，默认使用系统临时目录。
#>
param(
    [string]$Version = "1.0.0",
    [string]$OutputDir = (Join-Path $env:TEMP "VisioQuickExport-Release")
)

$ErrorActionPreference = 'Stop'

# 兼容经 cmd.exe 调用时环境变量未被展开的字面量路径（例如 "$env:TEMP\out"）。
function Expand-EnvironmentPath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $Path }
    $result = [string]$Path
    foreach ($name in [System.Environment]::GetEnvironmentVariables().Keys) {
        $value = [string][System.Environment]::GetEnvironmentVariable([string]$name)
        if ([string]::IsNullOrEmpty($value)) { continue }
        $pattern = [regex]::Escape('$env:' + [string]$name)
        $result = $result -replace $pattern, $value
    }
    return [System.Environment]::ExpandEnvironmentVariables($result)
}

$OutputDir = Expand-EnvironmentPath -Path $OutputDir

if ($Version -notmatch '^\d+\.\d+\.\d+(\.\d+)?$') {
    Write-Error "版本号格式无效：$Version（示例：1.0.0）"
    exit 1
}
if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    Write-Error "输出目录不能为空。"
    exit 1
}

$scriptDir    = Split-Path -Parent $MyInvocation.MyCommand.Path
$projectRoot  = Split-Path -Parent $scriptDir
$srcDir       = Join-Path $projectRoot "src"
$installerDir = Join-Path $srcDir "Installer"

$addinSources = @(
    (Join-Path $srcDir "VisioQuickExportAddin.cs"),
    (Join-Path $srcDir "ExportEngine.cs"),
    (Join-Path $srcDir "ExportSettings.cs"),
    (Join-Path $srcDir "SettingsForm.cs"),
    (Join-Path $srcDir "FileNamePromptForm.cs")
)
$ribbonPath = Join-Path $srcDir "ribbon.xml"

$installerSources = @(
    (Join-Path $installerDir "Program.cs"),
    (Join-Path $installerDir "InstallerEngine.cs"),
    (Join-Path $installerDir "SetupForm.cs")
)

foreach ($f in ($addinSources + @($ribbonPath) + $installerSources)) {
    if (-not (Test-Path -LiteralPath $f)) {
        Write-Error "缺少必要源文件：$f"
        exit 1
    }
}

# 1. 查找系统自带 .NET 4.x csc.exe
$cscCandidates = @(
    (Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"),
    (Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\csc.exe")
)
$cscPath = $cscCandidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $cscPath) {
    Write-Error "未找到 .NET Framework 4.x 编译器 (csc.exe)。请确认已安装 .NET Framework 4.x。"
    exit 1
}

# 2. 查找 GAC 中的 Office 与 Extensibility 程序集
function Find-GacDll {
    param([string[]]$Patterns)
    $found = @()
    foreach ($pat in $Patterns) {
        $items = Get-ChildItem -Path $pat -ErrorAction SilentlyContinue
        if ($items) { $found += $items }
    }
    if ($found.Count -eq 0) { return $null }
    return ($found | Sort-Object FullName -Descending | Select-Object -First 1).FullName
}

$officeDll = Find-GacDll @(
    (Join-Path $env:WINDIR "assembly\GAC_MSIL\office\*\OFFICE.dll"),
    (Join-Path $env:WINDIR "Microsoft.NET\assembly\GAC_MSIL\office\*\OFFICE.dll")
)
if (-not $officeDll) {
    Write-Error "未在 GAC 中找到 OFFICE.dll（Microsoft Office PIA）。请确认已安装 Microsoft Visio / Office。"
    exit 1
}

$extDll = Find-GacDll @(
    (Join-Path $env:WINDIR "assembly\GAC\Extensibility\*\extensibility.dll"),
    (Join-Path $env:WINDIR "assembly\GAC_MSIL\Extensibility\*\extensibility.dll"),
    (Join-Path $env:WINDIR "Microsoft.NET\assembly\GAC_MSIL\Extensibility\*\extensibility.dll")
)
if (-not $extDll) {
    Write-Error "未在 GAC 中找到 extensibility.dll（Office COM 加载项基础接口）。"
    exit 1
}

$tempDir = Join-Path $env:TEMP ("VisioQuickExport_Release_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

try {
    $addinDll = Join-Path $tempDir "VisioQuickExport.Addin.dll"

    Write-Host "[1/4] 正在编译 VisioQuickExport.Addin.dll ..." -ForegroundColor Cyan
    $addinArgs = @(
        "-nologo",
        "-target:library",
        "-platform:anycpu",
        "-optimize+",
        "-codepage:65001",
        "-utf8output",
        "-out:$addinDll",
        "-r:$officeDll",
        "-r:$extDll",
        "-r:Microsoft.CSharp.dll",
        "-r:System.dll",
        "-r:System.Core.dll",
        "-r:System.Drawing.dll",
        "-r:System.Windows.Forms.dll",
        "-resource:$ribbonPath,VisioQuickExport.ribbon.xml"
    ) + $addinSources
    $compileOutput = & $cscPath @addinArgs 2>&1
    if ($LASTEXITCODE -ne 0) {
        Write-Host $compileOutput -ForegroundColor Red
        throw "加载项编译失败（退出码 $LASTEXITCODE）。"
    }
    if (-not (Test-Path -LiteralPath $addinDll)) {
        throw "加载项编译未生成目标 DLL：$addinDll"
    }

    $verParts = $Version.Split('.')
    if ($verParts.Length -eq 3) { $fileVersion = "$Version.0" } else { $fileVersion = $Version }

    $assemblyInfoPath = Join-Path $tempDir "InstallerAssemblyInfo.cs"
    $assemblyInfo = @(
        "using System.Reflection;",
        '[assembly: AssemblyTitle("Visio Quick Export Setup")]',
        '[assembly: AssemblyProduct("Visio Quick Export")]',
        '[assembly: AssemblyCompany("Visio Quick Export")]',
        "[assembly: AssemblyVersion(""$fileVersion"")]",
        "[assembly: AssemblyFileVersion(""$fileVersion"")]",
        "[assembly: AssemblyInformationalVersion(""$Version"")]"
    ) -join "`r`n"
    [System.IO.File]::WriteAllText($assemblyInfoPath, $assemblyInfo, (New-Object System.Text.UTF8Encoding($true)))

    $manifestPath = Join-Path $tempDir "app.manifest"
    $manifest = @(
        '<?xml version="1.0" encoding="utf-8"?>',
        '<assembly manifestVersion="1.0" xmlns="urn:schemas-microsoft-com:asm.v1">',
        '  <assemblyIdentity version="1.0.0.0" name="VisioQuickExport.Setup" />',
        '  <trustInfo xmlns="urn:schemas-microsoft-com:asm.v3">',
        '    <security>',
        '      <requestedPrivileges>',
        '        <requestedExecutionLevel level="asInvoker" uiAccess="false" />',
        '      </requestedPrivileges>',
        '    </security>',
        '  </trustInfo>',
        '  <application xmlns="urn:schemas-microsoft-com:asm.v3">',
        '    <windowsSettings>',
        '      <dpiAware xmlns="http://schemas.microsoft.com/SMI/2005/WindowsSettings">true</dpiAware>',
        '    </windowsSettings>',
        '  </application>',
        '</assembly>'
    ) -join "`r`n"
    [System.IO.File]::WriteAllText($manifestPath, $manifest, (New-Object System.Text.UTF8Encoding($true)))

    $tempExe = Join-Path $tempDir "VisioQuickExport-Setup-v$Version.exe"
    Write-Host "[2/4] 正在编译安装程序并嵌入加载项 ..." -ForegroundColor Cyan
    $setupArgs = @(
        "-nologo",
        "-target:winexe",
        "-platform:anycpu",
        "-optimize+",
        "-codepage:65001",
        "-utf8output",
        "-out:$tempExe",
        "-r:System.dll",
        "-r:System.Core.dll",
        "-r:System.Drawing.dll",
        "-r:System.Windows.Forms.dll",
        "-resource:$addinDll,VisioQuickExport.Addin.dll",
        "-win32manifest:$manifestPath"
    ) + $installerSources + @($assemblyInfoPath)
    $compileOutput = & $cscPath @setupArgs 2>&1
    if ($LASTEXITCODE -ne 0) {
        Write-Host $compileOutput -ForegroundColor Red
        throw "安装程序编译失败（退出码 $LASTEXITCODE）。"
    }
    if (-not (Test-Path -LiteralPath $tempExe)) {
        throw "安装程序编译未生成目标 EXE：$tempExe"
    }

    Write-Host "[3/4] 正在输出发布产物 ..." -ForegroundColor Cyan
    if (-not (Test-Path -LiteralPath $OutputDir)) {
        New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
    }
    $finalExe = Join-Path $OutputDir "VisioQuickExport-Setup-v$Version.exe"
    Copy-Item -LiteralPath $tempExe -Destination $finalExe -Force

    Write-Host "[4/4] 正在计算文件校验值 ..." -ForegroundColor Cyan
    $fileInfo = Get-Item -LiteralPath $finalExe
    # 部分精简环境未提供 Get-FileHash cmdlet，改用 .NET 计算 SHA256。
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $fileStream = [System.IO.File]::OpenRead($finalExe)
        try {
            $hashBytes = $sha256.ComputeHash($fileStream)
        }
        finally {
            $fileStream.Dispose()
        }
    }
    finally {
        $sha256.Dispose()
    }
    $hash = ([System.BitConverter]::ToString($hashBytes)).Replace('-', '')
    Write-Host ""
    Write-Host "构建完成。" -ForegroundColor Green
    Write-Host "构建产物：$finalExe"
    Write-Host "文件大小：$($fileInfo.Length) 字节"
    Write-Host "SHA256：$hash"
}
finally {
    if (Test-Path -LiteralPath $tempDir) {
        Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

exit 0
