<#
.SYNOPSIS
    卸载 Visio 一键高分辨率导出插件（仅清理本插件注册项与本地文件，不触碰其他插件）。
.PARAMETER KeepSettings
    可选。保留 %LOCALAPPDATA%\VisioQuickExport\settings.ini，便于后续重装沿用配置。
#>
param(
    [switch]$KeepSettings
)

$ErrorActionPreference = 'Stop'

$progId = "VisioQuickExport.Addin"
$clsid  = "{8D6C2B1E-7A3F-4D0B-9E5C-5B2B9D4E7A10}"

Write-Host "[1/3] 正在移除当前用户 (HKCU) 插件注册项 ..." -ForegroundColor Cyan
$regPaths = @(
    "HKCU:\Software\Microsoft\Visio\Addins\$progId",
    "HKCU:\Software\Classes\$progId",
    "HKCU:\Software\Classes\CLSID\$clsid"
)
foreach ($rp in $regPaths) {
    if (Test-Path $rp) {
        Remove-Item -Path $rp -Recurse -Force
        Write-Host "  已删除：$rp"
    }
}

Write-Host "[2/3] 正在检查并清理历史 Trusted Locations 残留 ..." -ForegroundColor Cyan
$officeRoot = "HKCU:\Software\Microsoft\Office"
if (Test-Path $officeRoot) {
    Get-ChildItem -Path $officeRoot -ErrorAction SilentlyContinue | ForEach-Object {
        $tlRoot = Join-Path $_.PSPath "Visio\Security\Trusted Locations"
        if (Test-Path $tlRoot) {
            foreach ($oldKey in @("VisioQuickExport", "VisioQuickExportDev", "VisioQuickExportStartup")) {
                $p = Join-Path $tlRoot $oldKey
                if (Test-Path $p) {
                    Remove-Item -Path $p -Recurse -Force -ErrorAction SilentlyContinue
                    Write-Host "  已删除：$p"
                }
            }
        }
    }
}

Write-Host "[3/3] 正在清理本地部署目录 ..." -ForegroundColor Cyan
$installDir = Join-Path $env:LOCALAPPDATA "VisioQuickExport"
if (Test-Path -LiteralPath $installDir) {
    try {
        if ($KeepSettings) {
            Get-ChildItem -LiteralPath $installDir -Force | Where-Object { $_.Name -ne "settings.ini" } | ForEach-Object {
                Remove-Item -LiteralPath $_.FullName -Recurse -Force
            }
            Write-Host "  已清理程序文件（已保留 settings.ini）：$installDir"
        }
        else {
            Remove-Item -LiteralPath $installDir -Recurse -Force
            Write-Host "  已删除目录：$installDir"
        }
    }
    catch {
        Write-Host "部分文件正在被 Visio 占用，请完全退出 Visio 后再次运行 uninstall.ps1。" -ForegroundColor Red
        exit 2
    }
}

Write-Host ""
Write-Host "卸载完成。重启 Visio 后「一键导出」选项卡将不再显示。" -ForegroundColor Green
exit 0
