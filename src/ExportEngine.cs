using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace VisioQuickExport
{
    public enum ExportFormat
    {
        Tiff,
        Png,
        Jpg
    }

    public class ExportResult
    {
        public bool Succeeded { get; set; }
        public bool Canceled { get; set; }
        public string OutputPath { get; set; }
        public string ScopeLabel { get; set; }
        public string FormatLabel { get; set; }
        public string ErrorMessage { get; set; }
    }

    public sealed class VisioWindowOwner : IWin32Window
    {
        private readonly IntPtr _hwnd;

        public VisioWindowOwner(IntPtr hwnd)
        {
            _hwnd = hwnd;
        }

        public IntPtr Handle
        {
            get { return _hwnd; }
        }

        public static IWin32Window FromApp(object visioApp)
        {
            if (visioApp == null) return null;
            try
            {
                dynamic app = visioApp;
                int hwnd = (int)app.WindowHandle32;
                if (hwnd != 0)
                {
                    return new VisioWindowOwner(new IntPtr(hwnd));
                }
            }
            catch
            {
            }
            return null;
        }
    }

    public static class ExportEngine
    {
        // Visio COM enum constants (verified against Visio PIA 15.0)
        private const int VisTypeDrawing = 1;
        private const int VisAddHidden = 64;
        private const int VisAddNoWorkspace = 256;
        private const int VisCopyPasteNormal = 0;
        private const int VisCopyPasteNoTranslate = 1;

        private const int VisRasterUseCustomResolution = 3;
        private const int VisRasterPixelsPerInch = 0;
        private const int VisRasterFitToSourceSize = 2;
        private const int VisRasterInch = 2;
        private const int VisRaster24Bit = 3;
        private const int VisRasterNoRotation = 0;
        private const int VisRasterNoFlip = 0;
        private const int VisRasterNone = 0;
        private const int VisRasterLZW = 5;

        public static string GetExtension(ExportFormat format)
        {
            switch (format)
            {
                case ExportFormat.Png: return "png";
                case ExportFormat.Jpg: return "jpg";
                default: return "tif";
            }
        }

        public static string GetFormatLabel(ExportFormat format)
        {
            switch (format)
            {
                case ExportFormat.Png: return "PNG";
                case ExportFormat.Jpg: return "JPG";
                default: return "TIFF";
            }
        }

        public static string ResolveCurrentFolder(object visioApp, ExportSettings settings)
        {
            if (settings == null) settings = ExportSettings.Load();

            if (settings.PathMode == ExportPathMode.DocumentFolder && visioApp != null)
            {
                try
                {
                    dynamic win = FindDrawingWindow(visioApp);
                    if (win != null)
                    {
                        string docPath = (string)win.Document.Path;
                        if (IsValidLocalFolder(docPath))
                        {
                            return docPath.TrimEnd('\\');
                        }
                    }
                }
                catch
                {
                }
            }

            return settings.GetEffectiveFixedFolder();
        }

        public static ExportResult Execute(object visioApp, ExportFormat format, ExportSettings settings, IWin32Window owner)
        {
            ExportResult result = new ExportResult();
            result.FormatLabel = GetFormatLabel(format);

            if (visioApp == null)
            {
                result.ErrorMessage = "未连接到 Visio 实例。";
                return result;
            }
            if (settings == null)
            {
                settings = ExportSettings.Load();
            }

            dynamic app = visioApp;
            dynamic win = FindDrawingWindow(app);
            if (win == null)
            {
                result.ErrorMessage = "当前没有可导出的绘图窗口。";
                return result;
            }

            dynamic page = win.Page;
            int selCount = (int)win.Selection.Count;
            string scopeLabel = (selCount > 0) ? "选区" : "整页";
            string ext = GetExtension(format);
            string outPath = ResolveOutputPath(page, format, ext, scopeLabel, settings, owner, result);
            if (result.Canceled)
            {
                return result;
            }
            if (string.IsNullOrEmpty(outPath))
            {
                result.ErrorMessage = "无法确定导出文件的保存路径。";
                return result;
            }
            result.OutputPath = outPath;
            result.ScopeLabel = scopeLabel;

            try
            {
                string parentDir = Path.GetDirectoryName(outPath);
                if (!string.IsNullOrEmpty(parentDir) && !Directory.Exists(parentDir))
                {
                    Directory.CreateDirectory(parentDir);
                }

                ConfigureRaster(app, format, settings);

                if (selCount > 0)
                {
                    ExportSelection(app, win, outPath);
                }
                else
                {
                    page.Export(outPath);
                }

                ReActivateWindow(win);
                result.Succeeded = true;
                return result;
            }
            catch (COMException comEx)
            {
                ReActivateWindow(win);
                if (IsError920(comEx.ErrorCode))
                {
                    result.ErrorMessage = string.Format(
                        "导出失败：Visio 在生成高分辨率图像时出错（错误 920）。\r\n" +
                        "这通常是因为画布或选区过大，{0} DPI 下的像素尺寸超出了 Visio 处理上限。\r\n" +
                        "建议：点击“导出设置”将分辨率调低（例如 300 DPI），或缩小导出区域后重试。\r\n\r\n目标文件：{1}",
                        settings.Dpi, outPath);
                }
                else
                {
                    result.ErrorMessage = string.Format(
                        "导出失败（COM 错误 0x{0:X8}）：{1}\r\n\r\n目标文件：{2}",
                        comEx.ErrorCode, comEx.Message, outPath);
                }
                return result;
            }
            catch (Exception ex)
            {
                ReActivateWindow(win);
                result.ErrorMessage = string.Format("导出失败：{0}\r\n\r\n目标文件：{1}", ex.Message, outPath);
                return result;
            }
        }

        private static void ExportSelection(dynamic app, dynamic win, string outPath)
        {
            dynamic sel = win.Selection;
            dynamic tmpDoc = null;

            try
            {
                // 优先以隐藏方式新建临时文档，避免界面闪烁
                try
                {
                    tmpDoc = app.Documents.AddEx("", 0, VisAddHidden | VisAddNoWorkspace, 0);
                }
                catch
                {
                    tmpDoc = app.Documents.Add("");
                    try { app.ActiveWindow.Visible = false; } catch { }
                }

                dynamic tmpPage = tmpDoc.Pages.Item(1);

                // 复制选区（剪贴板被短暂占用时重试）
                Exception copyErr = null;
                for (int attempt = 1; attempt <= 10; attempt++)
                {
                    try
                    {
                        sel.Copy(VisCopyPasteNormal);
                        copyErr = null;
                        break;
                    }
                    catch (Exception ex)
                    {
                        copyErr = ex;
                        Thread.Sleep(100);
                    }
                }
                if (copyErr != null)
                {
                    throw new InvalidOperationException("无法复制选区到剪贴板（剪贴板正被其他程序占用）：" + copyErr.Message, copyErr);
                }

                // 粘贴到临时页（剪贴板被短暂占用时重试）
                Exception pasteErr = null;
                for (int attempt = 1; attempt <= 20; attempt++)
                {
                    try
                    {
                        tmpPage.Paste(VisCopyPasteNoTranslate);
                        if ((int)tmpPage.Shapes.Count > 0)
                        {
                            pasteErr = null;
                            break;
                        }
                    }
                    catch (Exception ex)
                    {
                        pasteErr = ex;
                    }
                    Thread.Sleep(100);
                }

                if (pasteErr != null && (int)tmpPage.Shapes.Count == 0)
                {
                    throw new InvalidOperationException("无法将选区粘贴到临时文档（剪贴板正被占用）：" + pasteErr.Message, pasteErr);
                }
                if ((int)tmpPage.Shapes.Count == 0)
                {
                    throw new InvalidOperationException("无法将选区粘贴到临时文档（剪贴板内容为空）。");
                }

                // Page.Export 天然按图形实际外接范围裁剪，无多余白边
                tmpPage.Export(outPath);
            }
            finally
            {
                if (tmpDoc != null)
                {
                    try
                    {
                        tmpDoc.Saved = true;
                        tmpDoc.Close();
                    }
                    catch
                    {
                    }
                }
            }
        }

        private static void ConfigureRaster(dynamic app, ExportFormat format, ExportSettings settings)
        {
            dynamic s = app.Settings;
            double dpi = (double)settings.Dpi;

            s.SetRasterExportResolution(VisRasterUseCustomResolution, dpi, dpi, VisRasterPixelsPerInch);
            s.SetRasterExportSize(VisRasterFitToSourceSize, 1.0, 1.0, VisRasterInch);

            s.RasterExportColorFormat = VisRaster24Bit;
            s.RasterExportRotation = VisRasterNoRotation;
            s.RasterExportFlip = VisRasterNoFlip;

            if (format == ExportFormat.Png && settings.PngTransparentBackground)
            {
                s.RasterExportUseTransparencyColor = true;
                s.RasterExportTransparencyColor = (uint)0x00FFFFFF;
            }
            else
            {
                s.RasterExportUseTransparencyColor = false;
            }

            if (format == ExportFormat.Tiff)
            {
                s.RasterExportDataCompression = (settings.TiffCompression == TiffCompressionMode.None)
                    ? VisRasterNone
                    : VisRasterLZW;
            }
            else if (format == ExportFormat.Jpg)
            {
                s.RasterExportQuality = settings.JpgQuality;
            }
        }

        private static dynamic FindDrawingWindow(dynamic app)
        {
            try
            {
                dynamic active = app.ActiveWindow;
                if (active != null && IsDrawingWindow(active))
                {
                    return active;
                }
            }
            catch
            {
            }

            try
            {
                dynamic windows = app.Windows;
                int count = (int)windows.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic w = windows.Item(i);
                    if (w != null && IsDrawingWindow(w))
                    {
                        return w;
                    }
                }
            }
            catch
            {
            }

            return null;
        }

        private static bool IsDrawingWindow(dynamic win)
        {
            try
            {
                return ((int)win.Document.Type) == VisTypeDrawing;
            }
            catch
            {
                return false;
            }
        }

        private static string ResolveOutputPath(dynamic page, ExportFormat format, string ext, string scopeLabel, ExportSettings settings, IWin32Window owner, ExportResult result)
        {
            dynamic doc = page.Document;
            string docRawName = "";
            string pageRawName = "";
            string docPath = "";

            try { docRawName = (string)doc.Name; } catch { }
            try { pageRawName = (string)page.Name; } catch { }
            try { docPath = (string)doc.Path; } catch { }

            string docName = SanitizeFileName(StripExtension(docRawName), "Visio");
            string pageName = SanitizeFileName(pageRawName, "Page");
            string stamp = DateTime.Now.ToString("HHmmss");
            string baseFileName = docName + "_" + pageName + "_" + stamp;

            string targetFolder;
            if (settings.PathMode == ExportPathMode.DocumentFolder && IsValidLocalFolder(docPath))
            {
                targetFolder = docPath.TrimEnd('\\');
            }
            else
            {
                targetFolder = settings.GetEffectiveFixedFolder();
            }

            if (settings.PathMode == ExportPathMode.PromptEachTime)
            {
                using (SaveFileDialog dlg = new SaveFileDialog())
                {
                    dlg.Title = "选择导出文件位置（" + GetFormatLabel(format) + "）";
                    dlg.FileName = baseFileName + "." + ext;
                    dlg.DefaultExt = ext;
                    dlg.AddExtension = true;
                    dlg.OverwritePrompt = true;
                    dlg.Filter = BuildFileDialogFilter(format);

                    string initialDir = IsValidLocalFolder(docPath) ? docPath.TrimEnd('\\') : targetFolder;
                    if (!string.IsNullOrEmpty(initialDir) && Directory.Exists(initialDir))
                    {
                        dlg.InitialDirectory = initialDir;
                    }

                    DialogResult dr = (owner != null) ? dlg.ShowDialog(owner) : dlg.ShowDialog();
                    if (dr != DialogResult.OK || string.IsNullOrEmpty(dlg.FileName))
                    {
                        result.Canceled = true;
                        return null;
                    }
                    return dlg.FileName;
                }
            }

            if (settings.PromptFileName)
            {
                using (FileNamePromptForm dlg = new FileNamePromptForm(
                    GetFormatLabel(format), ext, scopeLabel, settings.Dpi, targetFolder, baseFileName))
                {
                    DialogResult dr = (owner != null) ? dlg.ShowDialog(owner) : dlg.ShowDialog();
                    if (dr != DialogResult.OK || string.IsNullOrEmpty(dlg.SelectedFilePath))
                    {
                        result.Canceled = true;
                        return null;
                    }
                    return dlg.SelectedFilePath;
                }
            }

            return BuildUniqueFilePath(targetFolder, baseFileName, ext);
        }

        private static string BuildFileDialogFilter(ExportFormat format)
        {
            switch (format)
            {
                case ExportFormat.Png:
                    return "PNG 图像 (*.png)|*.png|所有文件 (*.*)|*.*";
                case ExportFormat.Jpg:
                    return "JPEG 图像 (*.jpg;*.jpeg)|*.jpg;*.jpeg|所有文件 (*.*)|*.*";
                default:
                    return "TIFF 图像 (*.tif;*.tiff)|*.tif;*.tiff|所有文件 (*.*)|*.*";
            }
        }

        private static string BuildUniqueFilePath(string folder, string baseFileName, string ext)
        {
            string candidate = Path.Combine(folder, baseFileName + "." + ext);
            if (!File.Exists(candidate))
            {
                return candidate;
            }

            for (int index = 2; index <= 999; index++)
            {
                string next = Path.Combine(folder, baseFileName + "_" + index + "." + ext);
                if (!File.Exists(next))
                {
                    return next;
                }
            }
            return candidate;
        }

        public static bool IsValidLocalFolder(string folder)
        {
            if (string.IsNullOrEmpty(folder)) return false;
            string trimmed = folder.Trim();
            if (trimmed.Length == 0) return false;
            if (trimmed.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                trimmed.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
            try
            {
                return Directory.Exists(trimmed);
            }
            catch
            {
                return false;
            }
        }

        public static string StripExtension(string fileName)
        {
            if (string.IsNullOrEmpty(fileName)) return "";
            int dot = fileName.LastIndexOf('.');
            if (dot > 0)
            {
                return fileName.Substring(0, dot);
            }
            return fileName;
        }

        public static string SanitizeFileName(string raw, string fallback)
        {
            if (string.IsNullOrEmpty(raw)) return fallback;
            string trimmed = raw.Trim();
            StringBuilder sb = new StringBuilder(trimmed.Length);
            for (int i = 0; i < trimmed.Length; i++)
            {
                char ch = trimmed[i];
                if ("\\/:*?\"<>|".IndexOf(ch) >= 0 || ch < 32)
                {
                    sb.Append('_');
                }
                else
                {
                    sb.Append(ch);
                }
            }

            string res = sb.ToString().TrimEnd('.', ' ');
            return string.IsNullOrEmpty(res) ? fallback : res;
        }

        private static bool IsError920(int errorCode)
        {
            int lo = errorCode & 0xFFFF;
            return (errorCode == 920) || (lo == 920);
        }

        private static void ReActivateWindow(dynamic win)
        {
            try
            {
                if (win != null) win.Activate();
            }
            catch
            {
            }
        }
    }
}
