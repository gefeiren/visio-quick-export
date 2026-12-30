# Visio 一键导出 v1.0.0 发布说明

发布日期：2026-12-30

## 版本概述

Visio 一键导出是面向 Microsoft Visio 桌面版的 COM 加载项，用于将选中图形或整页画布导出为 TIFF、PNG 或 JPG。本版本为首个版本，提供图形化安装包与脚本安装两种部署方式。

## 安装包内容

- 安装程序：`VisioQuickExport-Setup-v1.0.0.exe`，单文件自包含，无需管理员权限。
- 安装目录：`%LOCALAPPDATA%\VisioQuickExport\`。
- 部署文件：`VisioQuickExport.Addin.dll`、`Uninstall.exe`。
- 配置文件：`settings.ini`，仅在不存在时初始化，升级不覆盖已有配置。
- 注册项（均位于 HKCU）：
  - COM 组件：`VisioQuickExport.Addin`，CLSID `{8D6C2B1E-7A3F-4D0B-9E5C-5B2B9D4E7A10}`。
  - Visio 加载项：`VisioQuickExport.Addin`，显示名称「Visio 一键导出」。
  - Windows 卸载入口：`VisioQuickExport`，显示名称「Visio 一键导出」，版本 `1.0.0`。

## 安装方式

### 图形化安装

关闭所有 Visio 窗口后运行 `VisioQuickExport-Setup-v1.0.0.exe`，按向导完成安装或升级。安装完成后启动 Visio，在功能区选择「一键导出」选项卡。

命令行参数：

- `/S` 或 `--silent`：静默安装。成功返回 0；Visio 占用文件导致失败返回 2。
- `--uninstall`：启动图形化卸载界面。
- `--uninstall --silent` 或 `/S --uninstall`：静默卸载，配合 `--keep-settings` 保留 `settings.ini`。

### 脚本安装

在仓库根目录执行：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1
```

可选参数 `-OutputFolder` 设定默认导出目录，`-ResetSettings` 重置配置文件。

## 主要功能

- 导出格式与规格：TIFF、PNG、JPG，默认 600 DPI、24 位真彩色；TIFF 默认 LZW 无损压缩，JPG 默认质量 95，PNG 默认白底并可选透明背景。
- 选区导出：有选中图形时仅导出选区，按外接范围裁剪，无多余白边；未选中图形时导出当前页。
- 路径策略：固定导出目录、文档同目录优先、每次询问路径。
- 文件名交互：默认弹出文件名输入窗口，支持临时更改目录与重名覆盖确认；可关闭改为自动命名。
- 导出设置：DPI（72 至 2400）、TIFF 压缩、JPG 质量（1 至 100）、PNG 背景、成功提示、资源管理器定位。
- 卸载：支持通过 Windows 应用列表或控制面板卸载，卸载界面可选择保留 `settings.ini`。

## 系统要求

- Windows。
- Microsoft Visio 桌面版。
- .NET Framework 4.x。

## 已知限制

- 选区导出通过隐藏临时文档复制粘贴实现，过程会占用系统剪贴板并覆盖原有内容；剪贴板被其他程序占用时可能失败。
- 高分辨率导出超出 Visio 栅格渲染上限时会返回错误 920，需要降低 DPI 或缩小导出区域。
- 文档同目录优先策略仅对已保存到本地的文档生效，未保存文档与 http/https 路径回退到设定目录。

## 卸载

通过 Windows 设置的应用列表或控制面板卸载「Visio 一键导出」，或执行：

```powershell
& "$env:LOCALAPPDATA\VisioQuickExport\Uninstall.exe" --uninstall
```

使用脚本安装的版本执行 `scripts\uninstall.ps1`，附加 `-KeepSettings` 可保留配置文件。

## 许可证

MIT，Copyright 2026 gefeiren。完整条款见仓库 `LICENSE` 文件。
