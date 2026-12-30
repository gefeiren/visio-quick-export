<#
.SYNOPSIS
    编译并安装 Visio 一键高分辨率导出插件（纯 C# COM 加载项，无需管理员权限、无需 VBA/AccessVBOM）。
.PARAMETER OutputFolder
    可选。首次安装（或配合 -ResetSettings）时预设默认导出目录；默认保留已有 settings.ini。
.PARAMETER ResetSettings
    可选。将 settings.ini 重置为推荐配置。
#>
param(
    [string]$OutputFolder = "",
    [switch]$ResetSettings
)

$ErrorActionPreference = 'Stop'

$scriptDir   = Split-Path -Parent $MyInvocation.MyCommand.Path
$projectRoot = Split-Path -Parent $scriptDir
$srcDir      = Join-Path $projectRoot "src"

$csFiles = @(
    (Join-Path $srcDir "VisioQuickExportAddin.cs"),
    (Join-Path $srcDir "ExportEngine.cs"),
    (Join-Path $srcDir "ExportSettings.cs"),
    (Join-Path $srcDir "SettingsForm.cs"),
    (Join-Path $srcDir "FileNamePromptForm.cs")
)
$ribbonPath = Join-Path $srcDir "ribbon.xml"

foreach ($f in ($csFiles + @($ribbonPath))) {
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

# 3. 编译 DLL 到临时目录
$tempDir = Join-Path $env:TEMP ("VisioQuickExport_Build_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
$builtDll = Join-Path $tempDir "VisioQuickExport.Addin.dll"

try {
    Write-Host "[1/4] 正在编译 VisioQuickExport.Addin.dll ..." -ForegroundColor Cyan
    $cscArgs = @(
        "-nologo",
        "-target:library",
        "-platform:anycpu",
        "-optimize+",
        "-codepage:65001",
        "-utf8output",
        "-out:$builtDll",
        "-r:$officeDll",
        "-r:$extDll",
        "-r:Microsoft.CSharp.dll",
        "-r:System.dll",
        "-r:System.Core.dll",
        "-r:System.Drawing.dll",
        "-r:System.Windows.Forms.dll",
        "-resource:$ribbonPath,VisioQuickExport.ribbon.xml"
    ) + $csFiles

    $compileOutput = & $cscPath @cscArgs 2>&1
    if ($LASTEXITCODE -ne 0) {
        Write-Host $compileOutput -ForegroundColor Red
        throw "csc 编译失败（退出码 $LASTEXITCODE）。"
    }
    if (-not (Test-Path -LiteralPath $builtDll)) {
        throw "编译未生成目标 DLL：$builtDll"
    }

    $asmFullName = [System.Reflection.AssemblyName]::GetAssemblyName($builtDll).FullName

    # 4. 部署到 %LOCALAPPDATA%\VisioQuickExport
    Write-Host "[2/4] 正在部署到用户本地目录 ..." -ForegroundColor Cyan
    $installDir = Join-Path $env:LOCALAPPDATA "VisioQuickExport"
    New-Item -ItemType Directory -Path $installDir -Force | Out-Null

    $targetDll = Join-Path $installDir "VisioQuickExport.Addin.dll"
    try {
        Copy-Item -LiteralPath $builtDll -Destination $targetDll -Force
    }
    catch {
        Write-Host "无法覆盖 $targetDll ：文件正被占用。请先完全退出所有 Visio 窗口后重新运行本脚本。" -ForegroundColor Red
        exit 2
    }

    # 清理 v1 遗留的 .vssm 与锁文件（保留用户 settings.ini）
    foreach ($legacy in @("QuickExport.vssm", "~`$QuickExport.~vssm", "~`$`$QuickExport.~vssm")) {
        $lp = Join-Path $installDir $legacy
        if (Test-Path -LiteralPath $lp) {
            Remove-Item -LiteralPath $lp -Force -ErrorAction SilentlyContinue
        }
    }

    # 可选初始化 settings.ini
    $settingsPath = Join-Path $installDir "settings.ini"
    if ($ResetSettings -or (-not (Test-Path -LiteralPath $settingsPath)) -or (-not [string]::IsNullOrWhiteSpace($OutputFolder))) {
        $desktop = [Environment]::GetFolderPath([Environment+SpecialFolder]::DesktopDirectory)
        $folderToWrite = if (-not [string]::IsNullOrWhiteSpace($OutputFolder)) { $OutputFolder.Trim() } else { $desktop }

        if ($ResetSettings -or (-not (Test-Path -LiteralPath $settingsPath))) {
            $iniLines = @(
                "# VisioQuickExport Configuration",
                "PathMode=FixedFolder",
                "OutputFolder=$folderToWrite",
                "PromptFileName=true",
                "Dpi=600",
                "JpgQuality=95",
                "TiffCompression=LZW",
                "PngTransparentBackground=false",
                "ShowSuccessMessage=true",
                "RevealInExplorer=false"
            )
            [System.IO.File]::WriteAllLines($settingsPath, $iniLines, (New-Object System.Text.UTF8Encoding($false)))
        }
        elseif (-not [string]::IsNullOrWhiteSpace($OutputFolder)) {
            $existing = [System.IO.File]::ReadAllLines($settingsPath, [System.Text.Encoding]::UTF8)
            $updated = $false
            for ($i = 0; $i -lt $existing.Length; $i++) {
                if ($existing[$i] -match '^\s*OutputFolder\s*=') {
                    $existing[$i] = "OutputFolder=$folderToWrite"
                    $updated = $true
                }
            }
            if (-not $updated) { $existing += "OutputFolder=$folderToWrite" }
            [System.IO.File]::WriteAllLines($settingsPath, $existing, (New-Object System.Text.UTF8Encoding($false)))
        }
    }

    # 5. 注册 HKCU COM 与 Visio 加载项（免管理员权限，不影响任何其他插件）
    Write-Host "[3/4] 正在写入当前用户 (HKCU) 注册表 ..." -ForegroundColor Cyan
    $progId   = "VisioQuickExport.Addin"
    $clsid    = "{8D6C2B1E-7A3F-4D0B-9E5C-5B2B9D4E7A10}"
    $codeBase = "file:///" + ($targetDll -replace '\\', '/')

    New-Item -Path "HKCU:\Software\Classes\$progId" -Force | Out-Null
    Set-ItemProperty -Path "HKCU:\Software\Classes\$progId" -Name "(default)" -Value $progId
    New-Item -Path "HKCU:\Software\Classes\$progId\CLSID" -Force | Out-Null
    Set-ItemProperty -Path "HKCU:\Software\Classes\$progId\CLSID" -Name "(default)" -Value $clsid

    $clsKey = "HKCU:\Software\Classes\CLSID\$clsid"
    New-Item -Path $clsKey -Force | Out-Null
    Set-ItemProperty -Path $clsKey -Name "(default)" -Value $progId
    New-Item -Path "$clsKey\ProgId" -Force | Out-Null
    Set-ItemProperty -Path "$clsKey\ProgId" -Name "(default)" -Value $progId

    $ips = "$clsKey\InprocServer32"
    New-Item -Path $ips -Force | Out-Null
    Set-ItemProperty -Path $ips -Name "(default)" -Value "mscoree.dll"
    Set-ItemProperty -Path $ips -Name "ThreadingModel" -Value "Both"
    Set-ItemProperty -Path $ips -Name "Class" -Value "VisioQuickExport.Connect"
    Set-ItemProperty -Path $ips -Name "Assembly" -Value $asmFullName
    Set-ItemProperty -Path $ips -Name "RuntimeVersion" -Value "v4.0.30319"
    Set-ItemProperty -Path $ips -Name "CodeBase" -Value $codeBase

    $addinKey = "HKCU:\Software\Microsoft\Visio\Addins\$progId"
    New-Item -Path $addinKey -Force | Out-Null
    Set-ItemProperty -Path $addinKey -Name "FriendlyName" -Value "Visio 一键导出" -Type String
    Set-ItemProperty -Path $addinKey -Name "Description" -Value "一键按推荐配置导出选区或整页为 TIFF / PNG / JPG（支持自定义导出路径与分辨率）" -Type String
    Set-ItemProperty -Path $addinKey -Name "LoadBehavior" -Value 3 -Type DWord
    Set-ItemProperty -Path $addinKey -Name "CommandLineSafe" -Value 0 -Type DWord

    # 6. 清理 v1 遗留的 Trusted Location（纯 C# 插件无需 VBA 信任位置）
    Write-Host "[4/4] 正在清理旧版冗余配置 ..." -ForegroundColor Cyan
    $officeRoot = "HKCU:\Software\Microsoft\Office"
    if (Test-Path $officeRoot) {
        Get-ChildItem -Path $officeRoot -ErrorAction SilentlyContinue | ForEach-Object {
            $tlRoot = Join-Path $_.PSPath "Visio\Security\Trusted Locations"
            if (Test-Path $tlRoot) {
                foreach ($oldKey in @("VisioQuickExport", "VisioQuickExportDev", "VisioQuickExportStartup")) {
                    $p = Join-Path $tlRoot $oldKey
                    if (Test-Path $p) {
                        Remove-Item -Path $p -Recurse -Force -ErrorAction SilentlyContinue
                    }
                }
            }
        }
    }

    Write-Host ""
    Write-Host "安装完成！" -ForegroundColor Green
    Write-Host "  部署路径：$targetDll"
    Write-Host "  程序集  ：$asmFullName"
    Write-Host "  配置文件：$settingsPath"
    Write-Host ""
    Write-Host "使用提示：" -ForegroundColor Yellow
    Write-Host "  1. 若 Visio 正在运行，请重启 Visio 使插件生效。"
    Write-Host "  2. 打开任意绘图后，在顶部功能区点击「一键导出」选项卡即可使用。"
    Write-Host "  3. 点击「导出设置」可随时更改导出目录、路径策略、DPI 和压缩参数（即时生效，无需重装）。"
    Write-Host "  4. 右键任意导出按钮 -> 「添加到快速访问工具栏」，可在顶部标题栏一键触发。"
}
finally {
    if (Test-Path -LiteralPath $tempDir) {
        Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

exit 0
