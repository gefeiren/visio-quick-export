// VisioQuickExportAddin.cs
// Visio 纯 C# 单层 COM 加载项（无 VSTO、无 VBA/.vssm、无 AccessVBOM/Trusted Location 依赖）：
//   1. 通过 IRibbonExtensibility 在功能区添加“一键导出”选项卡；
//   2. 直接调用 Visio COM 接口按推荐配置一键导出选区或整页为 TIFF / PNG / JPG；
//   3. 提供“导出设置”弹窗与“打开目录”按钮，支持自定义导出路径与画质参数，持久化于 settings.ini。

using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Office.Core;

[assembly: AssemblyTitle("VisioQuickExport.Addin")]
[assembly: AssemblyDescription("Microsoft Visio 一键高分辨率导出插件（TIFF / PNG / JPG）")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]

namespace VisioQuickExport
{
    [ComVisible(true)]
    [Guid("8D6C2B1E-7A3F-4D0B-9E5C-5B2B9D4E7A10")]
    [ProgId("VisioQuickExport.Addin")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private object _app;
        private IRibbonUI _ribbon;
        private ExportSettings _settings;

        // ---------------- IDTExtensibility2 ----------------

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            _app = Application;
            _settings = ExportSettings.Load();
            Log("OnConnection mode=" + ConnectMode + " version=1.0.0");
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            Log("OnDisconnection mode=" + RemoveMode);
            _ribbon = null;
            _app = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom)
        {
            Log("OnStartupComplete");
        }

        public void OnBeginShutdown(ref Array custom)
        {
            Log("OnBeginShutdown");
        }

        // ---------------- IRibbonExtensibility ----------------

        public string GetCustomUI(string RibbonID)
        {
            string xml = LoadEmbeddedText("VisioQuickExport.ribbon.xml");
            Log("GetCustomUI(" + RibbonID + ") xml=" + (xml == null ? 0 : xml.Length));
            return xml ?? "";
        }

        public void OnRibbonLoad(IRibbonUI ribbonUI)
        {
            _ribbon = ribbonUI;
            Log("OnRibbonLoad");
        }

        // ---------------- Ribbon 动态提示 ----------------

        public string GetTiffScreentip(IRibbonControl control)
        {
            return "一键导出 TIFF";
        }

        public string GetPngScreentip(IRibbonControl control)
        {
            return "一键导出 PNG";
        }

        public string GetJpgScreentip(IRibbonControl control)
        {
            return "一键导出 JPG";
        }

        public string GetTiffSupertip(IRibbonControl control)
        {
            ExportSettings s = GetCurrentSettings();
            string comp = (s.TiffCompression == TiffCompressionMode.LZW) ? "LZW 无损压缩" : "无压缩";
            return string.Format("{0} DPI / 24 位真彩色 / {1}。有选中图形时只导出选区，未选中时导出当前整页。\n{2}",
                s.Dpi, comp, FormatPathHint(s));
        }

        public string GetPngSupertip(IRibbonControl control)
        {
            ExportSettings s = GetCurrentSettings();
            string bg = s.PngTransparentBackground ? "透明背景" : "白底";
            return string.Format("{0} DPI / 24 位真彩色 / {1}。有选中图形时只导出选区，未选中时导出当前整页。\n{2}",
                s.Dpi, bg, FormatPathHint(s));
        }

        public string GetJpgSupertip(IRibbonControl control)
        {
            ExportSettings s = GetCurrentSettings();
            return string.Format("{0} DPI / 24 位真彩色 / 质量 {1}%。有选中图形时只导出选区，未选中时导出当前整页。\n{2}",
                s.Dpi, s.JpgQuality, FormatPathHint(s));
        }

        public string GetSettingsSupertip(IRibbonControl control)
        {
            ExportSettings s = GetCurrentSettings();
            return "自定义导出目录、路径策略、分辨率（DPI）、压缩参数与提示方式。\n" + s.GetBriefSummary();
        }

        public string GetOpenFolderSupertip(IRibbonControl control)
        {
            ExportSettings s = GetCurrentSettings();
            string folder = ExportEngine.ResolveCurrentFolder(_app, s);
            return "在资源管理器中打开当前生效的导出目录：\n" + folder;
        }

        // ---------------- Ribbon 按钮回调 ----------------

        public void OnExportTiff(IRibbonControl control) { HandleExport(ExportFormat.Tiff); }
        public void OnExportPng(IRibbonControl control) { HandleExport(ExportFormat.Png); }
        public void OnExportJpg(IRibbonControl control) { HandleExport(ExportFormat.Jpg); }

        public void OnOpenSettings(IRibbonControl control)
        {
            try
            {
                ExportSettings current = ExportSettings.Load();
                IWin32Window owner = VisioWindowOwner.FromApp(_app);
                using (SettingsForm form = new SettingsForm(current))
                {
                    DialogResult dr = (owner != null) ? form.ShowDialog(owner) : form.ShowDialog();
                    if (dr == DialogResult.OK)
                    {
                        _settings = form.ResultSettings;
                        _settings.Save();
                        InvalidateRibbon();
                        Log("Settings updated: " + _settings.GetBriefSummary());
                    }
                }
            }
            catch (Exception ex)
            {
                Log("OnOpenSettings error: " + ex);
                ShowMessage("打开导出设置失败：" + ex.Message, MessageBoxIcon.Error);
            }
        }

        public void OnOpenFolder(IRibbonControl control)
        {
            try
            {
                ExportSettings s = ExportSettings.Load();
                string folder = ExportEngine.ResolveCurrentFolder(_app, s);
                if (!Directory.Exists(folder))
                {
                    Directory.CreateDirectory(folder);
                }
                Process.Start("explorer.exe", "\"" + folder + "\"");
            }
            catch (Exception ex)
            {
                Log("OnOpenFolder error: " + ex);
                ShowMessage("无法打开导出目录：" + ex.Message, MessageBoxIcon.Warning);
            }
        }

        // ---------------- 内部辅助 ----------------

        private void HandleExport(ExportFormat format)
        {
            try
            {
                _settings = ExportSettings.Load();
                IWin32Window owner = VisioWindowOwner.FromApp(_app);
                ExportResult result = ExportEngine.Execute(_app, format, _settings, owner);

                if (result.Canceled)
                {
                    return;
                }

                if (!result.Succeeded)
                {
                    Log("Export failed (" + format + "): " + result.ErrorMessage);
                    ShowMessage(result.ErrorMessage ?? "导出失败。", MessageBoxIcon.Warning);
                    return;
                }

                Log(string.Format("Exported {0} ({1}, {2} DPI): {3}",
                    result.ScopeLabel, result.FormatLabel, _settings.Dpi, result.OutputPath));

                if (_settings.RevealInExplorer && File.Exists(result.OutputPath))
                {
                    try
                    {
                        Process.Start("explorer.exe", "/select,\"" + result.OutputPath + "\"");
                    }
                    catch (Exception ex)
                    {
                        Log("RevealInExplorer warning: " + ex.Message);
                    }
                }

                if (_settings.ShowSuccessMessage)
                {
                    string msg = string.Format("已导出{0}（{1}，{2} DPI）：\r\n{3}",
                        result.ScopeLabel, result.FormatLabel, _settings.Dpi, result.OutputPath);
                    ShowMessage(msg, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                Log("HandleExport unexpected error: " + ex);
                ShowMessage("导出过程发生未预期错误：" + ex.Message, MessageBoxIcon.Error);
            }
        }

        private ExportSettings GetCurrentSettings()
        {
            if (_settings == null)
            {
                _settings = ExportSettings.Load();
            }
            return _settings;
        }

        private static string FormatPathHint(ExportSettings s)
        {
            if (s.PathMode == ExportPathMode.PromptEachTime)
            {
                return "当前路径策略：每次询问（默认起始目录：" + s.GetEffectiveFixedFolder() + "）";
            }
            if (s.PathMode == ExportPathMode.DocumentFolder)
            {
                return "当前路径策略：文档同目录优先（回退目录：" + s.GetEffectiveFixedFolder() + "）";
            }
            return "当前导出目录：" + s.GetEffectiveFixedFolder();
        }

        private void InvalidateRibbon()
        {
            try
            {
                if (_ribbon != null) _ribbon.Invalidate();
            }
            catch
            {
            }
        }

        private void ShowMessage(string text, MessageBoxIcon icon)
        {
            IWin32Window owner = VisioWindowOwner.FromApp(_app);
            if (owner != null)
            {
                MessageBox.Show(owner, text, "Visio 一键导出", MessageBoxButtons.OK, icon);
            }
            else
            {
                MessageBox.Show(text, "Visio 一键导出", MessageBoxButtons.OK, icon);
            }
        }

        private static string LoadEmbeddedText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream s = asm.GetManifestResourceStream(resourceName))
            {
                if (s == null) return null;
                using (StreamReader r = new StreamReader(s, Encoding.UTF8))
                {
                    return r.ReadToEnd();
                }
            }
        }

        private static void Log(string message)
        {
            try
            {
                string dir = ExportSettings.GetAppDataDir();
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                string logPath = Path.Combine(dir, "addin.log");
                FileInfo fi = new FileInfo(logPath);
                if (fi.Exists && fi.Length > 200 * 1024) fi.Delete();
                File.AppendAllText(logPath,
                    string.Format("[{0:yyyy-MM-dd HH:mm:ss}] {1}{2}", DateTime.Now, message, Environment.NewLine),
                    Encoding.UTF8);
            }
            catch
            {
            }
        }
    }
}
