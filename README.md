# Visio 一键高分辨率导出插件（Visio Quick Export）

面向 Microsoft Visio（桌面版）的轻量级纯 C# COM 加载项，用于一键将当前选中图形或整页画布按推荐出版/科研参数导出为 **TIFF / PNG / JPG**，并支持自定义导出路径与参数持久化。

## 核心特性

- **零依赖纯 C# COM 架构**：使用 Windows 自带 `.NET Framework 4.x csc.exe` 编译为单个 DLL，**不依赖 VSTO 运行时、不需要 VBA 宏模具（`.vssm`）、无需开启 `AccessVBOM`、无需配置 Trusted Location**，且全程仅写 `HKCU` 注册表（免管理员权限）。
- **智能选区 / 整页识别**：
  - 画布有选中图形时：仅导出所选图形，**紧贴选区边界无多余白边**；
  - 未选中任何图形时：导出当前页全部图形外接范围。
- **开箱即用的推荐导出规格**：
  - 分辨率：**600 DPI**（可在设置面板调整为 300 / 600 / 1200 或 72–2400 任意整数）
  - 色彩深度：**24 位真彩色**
  - **TIFF**：默认 **LZW 无损压缩**（适合学术论文投稿与高保真归档）
  - **PNG**：24 位无损位图（默认白底兼容性最佳，可选开启透明背景）
  - **JPG**：默认质量 **95%**
- **灵活的导出路径管理**：
  - **固定导出目录（默认）**：统一输出到你设定的目标文件夹（初始默认桌面），在功能区点“导出设置”随时更换；
  - **文档同目录优先**：本地已保存 `.vsdx` 导出至同目录，未保存文档或 OneDrive/SharePoint 云路径自动回退到设定目录；
  - **每次导出询问**：弹出标准保存对话框确认路径与文件名。
- **快捷输入文件名与防覆盖**：点击导出后默认弹出简洁文件名输入框（自动显示当前识别的是「选区」还是「整页」、导出目录与 DPI，预填推荐名并全选，直接键入新名称回车即可，遇到重名自动二次确认防误覆盖）；也可在「导出设置」中关闭弹窗改为全自动命名（`<文档名>_<页名>_<HHMMSS>.<ext>`）。
- **与其他插件和平共存**：独立注册在 `HKCU\Software\Microsoft\Visio\Addins\VisioQuickExport.Addin`，与“Visio流程图部落”等既有插件互不干扰。

---

## 安装与升级

> 安装前建议先关闭正在运行的 Visio（避免 DLL 被占用）。

在 PowerShell 中进入项目目录后执行：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1
```

可选参数：

```powershell
# 安装同时预设默认导出目录（不改变已有配置的其他项）
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1 -OutputFolder "D:\Figures"

# 重新安装并将 settings.ini 重置为推荐默认值
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1 -ResetSettings
```

安装脚本会自动完成编译、部署至 `%LOCALAPPDATA%\VisioQuickExport\VisioQuickExport.Addin.dll` 及当前用户注册表写入，支持反复运行实现幂等升级。

---

## 使用说明

1. 启动（或重启）Microsoft Visio，打开或新建任意绘图；
2. 点击顶部功能区的 **“一键导出”** 选项卡：
   - **导出 TIFF / 导出 PNG / 导出 JPG**：选中需要导出的图形后点击即只导出选区；点击空白处取消选中后点击即导出当前整页。
   - **导出设置**：打开配置面板，可修改导出路径模式、设定目录、DPI、TIFF 压缩方式、JPG 质量、PNG 透明背景、是否弹出成功提示框及是否在资源管理器中定位文件。保存后即时生效，持久化于 `%LOCALAPPDATA%\VisioQuickExport\settings.ini`。
   - **打开目录**：一键在资源管理器中打开当前生效的输出目录。
3. **固定到快速访问工具栏（QAT）**：右键点击任意导出按钮 → 选择 **“添加到快速访问工具栏”**，之后无需切页签即可在 Visio 窗口左上角随时一键导出。

---

## 卸载

关闭所有 Visio 窗口后运行：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\uninstall.ps1
```

若希望卸载时保留 `settings.ini` 配置以便日后重装：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\uninstall.ps1 -KeepSettings
```

卸载脚本仅删除本插件自身的 `HKCU` 注册表项与 `%LOCALAPPDATA%\VisioQuickExport` 目录，不会影响 Visio 其他设置或第三方插件。

---

## 目录结构

```text
visio-quick-export/
├── src/
│   ├── VisioQuickExportAddin.cs   # COM 加载项入口（IDTExtensibility2 + IRibbonExtensibility）与按钮回调
│   ├── ExportEngine.cs            # 导出引擎（选区裁剪、栅格配置、路径解析、Error 920 处理）
│   ├── ExportSettings.cs          # settings.ini 配置读写与推荐默认值
│   ├── SettingsForm.cs            # WinForms 导出设置窗口
│   ├── FileNamePromptForm.cs      # WinForms 快捷文件名输入窗口
│   └── ribbon.xml                 # 功能区 RibbonX 定义（编译时嵌入 DLL）
├── scripts/
│   ├── install.ps1                # 一键编译、部署与 HKCU 注册（幂等）
│   └── uninstall.ps1              # 卸载脚本
└── README.md
```

---

## 常见问题排查

1. **重启 Visio 后看不到“一键导出”选项卡**
   - 在 Visio 中打开 `文件 -> 选项 -> 加载项`，底部“管理”选择 `COM 加载项` → 点击“转到”，确认勾选了 **“Visio 一键导出”**。
   - 若曾因异常被 Visio 禁用，可重新运行一次 `scripts\install.ps1` 将 `LoadBehavior` 恢复为 `3` 后重启 Visio。
   - 查看 `%LOCALAPPDATA%\VisioQuickExport\addin.log` 可定位加载或运行期日志。
2. **导出高分辨率图片时报“错误 920”**
   - 表示当前图形物理尺寸 × DPI 超过了 Visio 栅格渲染引擎的像素上限。请点击 **“导出设置”** 将分辨率调低（例如从 `600` 改为 `300` DPI），或框选更小的区域后重试。
3. **选区导出提示“剪贴板被占用”**
   - 因 Visio 的 `Selection.Export` 原生行为仍会导出整页，本插件在仅导出选区时需通过隐藏临时文档复制粘贴以实现无白边裁剪，过程会短暂借用系统剪贴板（会覆盖原有剪贴板内容，并在被占时自动重试最多 20 次）。若仍失败，请暂时暂停剪贴板历史/同步工具后重试。
4. **修改按钮文案或图标**
   - 编辑 `src\ribbon.xml` 后重新运行 `scripts\install.ps1` 即可生效。
