# Visio 一键导出（Visio Quick Export）

Visio 一键导出是面向 Microsoft Visio 桌面版的 COM 加载项，可将当前选中图形或整页画布导出为 TIFF、PNG 或 JPG。插件编译为单个 DLL，仅写入当前用户注册表（HKCU），无需管理员权限，不依赖 VSTO 或 VBA 宏。

## 功能说明

- 导出格式：TIFF（`.tif`）、PNG（`.png`）、JPG（`.jpg`）。
- 导出范围：存在选中图形时导出选区，按选区外接范围裁剪，无多余白边；未选中图形时导出当前页全部图形。
- 导出规格：默认 600 DPI、24 位真彩色；DPI 可在 72 至 2400 之间调整（预设 300 / 600 / 1200）；TIFF 默认 LZW 无损压缩，可切换为无压缩；JPG 默认质量 95，可设置 1 至 100；PNG 默认白底，可开启透明背景。
- 文件名：默认在导出前显示文件名输入窗口，列出导出范围、格式、DPI 与保存目录，可临时更改目录，按回车确认导出；目标文件已存在时要求确认覆盖。关闭该选项后按 `<文档名>_<页名>_<HHMMSS>.<扩展名>` 自动命名，重名时依次追加 `_2` 至 `_999`。
- 导出路径：
  - 固定导出目录（默认）：导出到设定目录，初始为当前用户桌面。
  - 文档同目录优先：已保存到本地的文档导出到所在目录；未保存文档或 http/https 路径回退到设定目录。
  - 每次询问路径：每次导出时通过保存对话框选择保存位置与文件名。
- 导出后行为：可开启成功提示（显示导出范围、格式、DPI 与输出路径），可设置在资源管理器中定位输出文件。
- 与其他加载项相互独立：插件的 COM 与 Visio 加载项注册项位于当前用户注册表的独立键下，不修改其他 Visio 加载项。

## 安装

安装或升级前请关闭所有 Visio 窗口。

### 图形化安装包

运行 `VisioQuickExport-Setup-v1.0.0.exe` 并按界面提示完成安装。安装程序为单文件自包含程序，将 `VisioQuickExport.Addin.dll` 与 `Uninstall.exe` 部署到 `%LOCALAPPDATA%\VisioQuickExport\`，写入当前用户的 COM 注册项、Visio 加载项注册项与 Windows 卸载入口。安装过程不需要管理员权限。

| 参数 | 说明 |
| --- | --- |
| 无参数 | 启动图形化安装或升级向导 |
| `/S` 或 `--silent` | 静默安装。成功返回 0；因 Visio 占用文件而失败返回 2 |
| `--uninstall` | 启动图形化卸载界面，可选择保留 `settings.ini` |
| `--uninstall --silent` 或 `/S --uninstall` | 静默卸载 |
| `--keep-settings` | 与静默卸载配合，保留 `settings.ini` |

升级安装保留已有的 `settings.ini`，仅在配置文件不存在时写入默认配置。

### 脚本安装

脚本安装从源码编译并部署插件，需要 .NET Framework 4.x 与已安装的 Microsoft Visio（用于提供 GAC 中的 `OFFICE.dll` 与 `extensibility.dll`）。

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1 -OutputFolder "D:\Figures"
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1 -ResetSettings
```

`install.ps1` 调用系统自带的 `csc.exe` 编译 `VisioQuickExport.Addin.dll`，部署到 `%LOCALAPPDATA%\VisioQuickExport\`，写入 HKCU 注册项，并清理旧版本遗留的 `.vssm` 文件与 Trusted Locations 项。脚本可重复执行。`-OutputFolder` 用于首次安装时设定默认导出目录，或在已有配置时仅更新 `OutputFolder`；`-ResetSettings` 将 `settings.ini` 重置为默认配置。

## 使用

1. 启动或重启 Microsoft Visio，打开或新建绘图。
2. 在功能区选择「一键导出」选项卡。
   - 「导出 TIFF」「导出 PNG」「导出 JPG」：选中图形时导出选区，未选中时导出当前页。
   - 「导出设置」：设置路径策略、目标或回退目录、文件名弹窗、DPI、TIFF 压缩方式、JPG 质量、PNG 透明背景、成功提示与资源管理器定位。保存后即时生效。
   - 「打开目录」：在资源管理器中打开当前生效的导出目录。
3. 可将按钮添加到快速访问工具栏：右键单击按钮，选择「添加到快速访问工具栏」。

配置保存于 `%LOCALAPPDATA%\VisioQuickExport\settings.ini`。运行日志写入同目录的 `addin.log`，日志超过 200 KB 时在下次写入前清空。

## 卸载

图形化安装的版本可在 Windows 设置的应用列表或控制面板中找到「Visio 一键导出」执行卸载，也可运行：

```powershell
& "$env:LOCALAPPDATA\VisioQuickExport\Uninstall.exe" --uninstall
```

图形化卸载界面提供保留 `settings.ini` 的选项。

脚本安装的版本运行：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\uninstall.ps1
powershell -ExecutionPolicy Bypass -File .\scripts\uninstall.ps1 -KeepSettings
```

卸载仅删除插件自身的 COM 与 Visio 加载项注册项以及 `%LOCALAPPDATA%\VisioQuickExport\` 目录（指定 `-KeepSettings` 时保留 `settings.ini`），不影响 Visio 其他设置或第三方加载项。

## 从源码构建

需要 Windows、.NET Framework 4.x 与已安装的 Microsoft Visio。在仓库根目录执行：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\build-release.ps1
```

脚本先编译 `VisioQuickExport.Addin.dll`，再将其作为嵌入资源写入安装程序，生成 `VisioQuickExport-Setup-v1.0.0.exe`。

## 常见问题

- 功能区未显示「一键导出」：在 Visio 中选择「文件 → 选项 → 加载项」，底部「管理」选择「COM 加载项」并点击「转到」，确认「Visio 一键导出」已勾选。若加载项曾被禁用，重新安装或运行 `scripts\install.ps1` 恢复 `LoadBehavior` 后重启 Visio。日志位于 `%LOCALAPPDATA%\VisioQuickExport\addin.log`。
- 导出时报错误 920：画布或选区在所选 DPI 下的像素尺寸超出 Visio 栅格导出上限。可在「导出设置」中降低 DPI（例如由 600 调整为 300），或缩小导出范围后重试。
- 选区导出提示剪贴板被占用：选区导出通过隐藏临时文档复制粘贴实现裁剪，过程会占用系统剪贴板并覆盖原有内容。复制最多重试 10 次，粘贴最多重试 20 次，间隔 100 毫秒。仍然失败时，请暂停剪贴板历史或同步工具后重试。
- 修改功能区按钮或文案：编辑 `src\ribbon.xml` 后重新构建或运行 `scripts\install.ps1` 安装。

## 目录结构

```text
visio-quick-export/
├── src/
│   ├── VisioQuickExportAddin.cs    COM 加载项入口与功能区回调
│   ├── ExportEngine.cs             导出引擎与选区裁剪
│   ├── ExportSettings.cs           settings.ini 读写与默认配置
│   ├── SettingsForm.cs             导出设置窗口
│   ├── FileNamePromptForm.cs       文件名输入窗口
│   ├── ribbon.xml                  功能区定义
│   └── Installer/                  图形化安装与卸载程序
├── scripts/
│   ├── build-release.ps1           构建安装包
│   ├── install.ps1                 脚本安装
│   └── uninstall.ps1               脚本卸载
├── docs/
│   └── RELEASE_NOTES.md            v1.0.0 发布说明
├── CHANGELOG.md
├── LICENSE
└── README.md
```

## 许可证

MIT，版权归 gefeiren 所有，详见 [LICENSE](LICENSE)。
