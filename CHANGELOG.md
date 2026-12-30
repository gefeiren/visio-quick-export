# 更新日志

## 1.0.0 (2026-12-30)

### 新增

- 功能区「一键导出」选项卡：导出 TIFF、导出 PNG、导出 JPG、导出设置、打开目录。
- 选区与整页导出。有选中图形时按选区外接范围裁剪导出，无多余白边；无选中图形时导出当前页全部图形。
- 导出参数配置：默认 600 DPI、24 位真彩色；DPI 支持 72 至 2400；TIFF 支持 LZW 无损压缩与无压缩；JPG 质量支持 1 至 100；PNG 支持白底与透明背景。
- 三种导出路径策略：固定导出目录、文档同目录优先、每次询问路径。
- 导出前文件名输入窗口：显示导出范围、格式、DPI 与保存目录，支持临时更改目录、回车确认与重名覆盖确认。
- 关闭文件名弹窗后按 `<文档名>_<页名>_<HHMMSS>.<扩展名>` 自动命名，重名时追加 `_2` 至 `_999`。
- 导出设置窗口与 `%LOCALAPPDATA%\VisioQuickExport\settings.ini` 配置持久化，支持恢复默认配置。
- 导出成功提示与在资源管理器中定位文件选项。
- 图形化安装包 `VisioQuickExport-Setup-v1.0.0.exe`：单文件自包含，安装至 `%LOCALAPPDATA%\VisioQuickExport\`，写入当前用户 COM 注册项、Visio 加载项注册项与 Windows 卸载入口。
- 安装程序命令行支持：`/S`、`--silent` 静默安装，`--uninstall` 图形化卸载，`--uninstall --silent` 或 `/S --uninstall` 静默卸载，`--keep-settings` 保留 `settings.ini`。
- 卸载程序 `Uninstall.exe` 支持图形界面卸载、保留配置与自删除。
- 脚本安装与卸载：`scripts/install.ps1`（支持 `-OutputFolder`、`-ResetSettings`）与 `scripts/uninstall.ps1`（支持 `-KeepSettings`）。
- 发行构建脚本 `scripts/build-release.ps1`，将编译后的 `VisioQuickExport.Addin.dll` 嵌入安装程序。
- 错误 920 诊断提示与 `addin.log` 运行日志（超过 200 KB 自动清空）。
- MIT 许可证。
