using System;
using System.IO;
using System.Text;

namespace VisioQuickExport
{
    public enum ExportPathMode
    {
        FixedFolder = 0,
        DocumentFolder = 1,
        PromptEachTime = 2
    }

    public enum TiffCompressionMode
    {
        LZW = 0,
        None = 1
    }

    public class ExportSettings
    {
        public const int RecommendedDpi = 600;
        public const int RecommendedJpgQuality = 95;
        public const int MinDpi = 72;
        public const int MaxDpi = 2400;

        public ExportPathMode PathMode { get; set; }
        public string OutputFolder { get; set; }
        public bool PromptFileName { get; set; }
        public int Dpi { get; set; }
        public int JpgQuality { get; set; }
        public TiffCompressionMode TiffCompression { get; set; }
        public bool PngTransparentBackground { get; set; }
        public bool ShowSuccessMessage { get; set; }
        public bool RevealInExplorer { get; set; }

        public ExportSettings()
        {
            ResetToRecommended();
        }

        public void ResetToRecommended()
        {
            PathMode = ExportPathMode.FixedFolder;
            OutputFolder = GetDefaultDesktopFolder();
            PromptFileName = true;
            Dpi = RecommendedDpi;
            JpgQuality = RecommendedJpgQuality;
            TiffCompression = TiffCompressionMode.LZW;
            PngTransparentBackground = false;
            ShowSuccessMessage = true;
            RevealInExplorer = false;
        }

        public ExportSettings Clone()
        {
            ExportSettings copy = new ExportSettings();
            copy.PathMode = this.PathMode;
            copy.OutputFolder = this.OutputFolder;
            copy.PromptFileName = this.PromptFileName;
            copy.Dpi = this.Dpi;
            copy.JpgQuality = this.JpgQuality;
            copy.TiffCompression = this.TiffCompression;
            copy.PngTransparentBackground = this.PngTransparentBackground;
            copy.ShowSuccessMessage = this.ShowSuccessMessage;
            copy.RevealInExplorer = this.RevealInExplorer;
            return copy;
        }

        public static string GetAppDataDir()
        {
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(localAppData, "VisioQuickExport");
        }

        public static string GetSettingsFilePath()
        {
            return Path.Combine(GetAppDataDir(), "settings.ini");
        }

        public static string GetDefaultDesktopFolder()
        {
            string desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            if (!string.IsNullOrEmpty(desktop)) return desktop;
            string profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            return Path.Combine(profile, "Desktop");
        }

        public string GetEffectiveFixedFolder()
        {
            string folder = (OutputFolder ?? "").Trim();
            if (string.IsNullOrEmpty(folder))
            {
                return GetDefaultDesktopFolder();
            }
            return folder;
        }

        public string GetPathModeDisplayName()
        {
            switch (PathMode)
            {
                case ExportPathMode.DocumentFolder:
                    return "文档同目录优先";
                case ExportPathMode.PromptEachTime:
                    return "每次询问路径";
                default:
                    return "固定导出目录";
            }
        }

        public string GetBriefSummary()
        {
            string tiffDesc = (TiffCompression == TiffCompressionMode.LZW) ? "LZW" : "无压缩";
            return string.Format("当前配置：{0} DPI | TIFF {1} | JPG {2}% | 模式：{3} | 目录：{4}",
                Dpi, tiffDesc, JpgQuality, GetPathModeDisplayName(), GetEffectiveFixedFolder());
        }

        public static ExportSettings Load()
        {
            return LoadFrom(GetSettingsFilePath());
        }

        public static ExportSettings LoadFrom(string filePath)
        {
            ExportSettings settings = new ExportSettings();
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            {
                return settings;
            }

            try
            {
                string[] lines = File.ReadAllLines(filePath, Encoding.UTF8);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i].Trim();
                    if (line.Length == 0 || line.StartsWith("#") || line.StartsWith(";")) continue;

                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;

                    string key = line.Substring(0, eq).Trim();
                    string val = line.Substring(eq + 1).Trim();

                    if (string.Equals(key, "PathMode", StringComparison.OrdinalIgnoreCase))
                    {
                        ExportPathMode mode;
                        if (Enum.TryParse<ExportPathMode>(val, true, out mode))
                        {
                            settings.PathMode = mode;
                        }
                    }
                    else if (string.Equals(key, "OutputFolder", StringComparison.OrdinalIgnoreCase))
                    {
                        if (!string.IsNullOrEmpty(val))
                        {
                            settings.OutputFolder = val;
                        }
                    }
                    else if (string.Equals(key, "PromptFileName", StringComparison.OrdinalIgnoreCase))
                    {
                        bool b;
                        if (bool.TryParse(val, out b))
                        {
                            settings.PromptFileName = b;
                        }
                    }
                    else if (string.Equals(key, "Dpi", StringComparison.OrdinalIgnoreCase))
                    {
                        int dpi;
                        if (int.TryParse(val, out dpi) && dpi >= MinDpi && dpi <= MaxDpi)
                        {
                            settings.Dpi = dpi;
                        }
                    }
                    else if (string.Equals(key, "JpgQuality", StringComparison.OrdinalIgnoreCase))
                    {
                        int q;
                        if (int.TryParse(val, out q) && q >= 1 && q <= 100)
                        {
                            settings.JpgQuality = q;
                        }
                    }
                    else if (string.Equals(key, "TiffCompression", StringComparison.OrdinalIgnoreCase))
                    {
                        TiffCompressionMode comp;
                        if (Enum.TryParse<TiffCompressionMode>(val, true, out comp))
                        {
                            settings.TiffCompression = comp;
                        }
                    }
                    else if (string.Equals(key, "PngTransparentBackground", StringComparison.OrdinalIgnoreCase))
                    {
                        bool b;
                        if (bool.TryParse(val, out b))
                        {
                            settings.PngTransparentBackground = b;
                        }
                    }
                    else if (string.Equals(key, "ShowSuccessMessage", StringComparison.OrdinalIgnoreCase))
                    {
                        bool b;
                        if (bool.TryParse(val, out b))
                        {
                            settings.ShowSuccessMessage = b;
                        }
                    }
                    else if (string.Equals(key, "RevealInExplorer", StringComparison.OrdinalIgnoreCase))
                    {
                        bool b;
                        if (bool.TryParse(val, out b))
                        {
                            settings.RevealInExplorer = b;
                        }
                    }
                }
            }
            catch
            {
                // 配置文件损坏时保持默认推荐配置
            }

            return settings;
        }

        public void Save()
        {
            SaveTo(GetSettingsFilePath());
        }

        public void SaveTo(string filePath)
        {
            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("# VisioQuickExport Configuration");
            sb.AppendLine("PathMode=" + PathMode.ToString());
            sb.AppendLine("OutputFolder=" + GetEffectiveFixedFolder());
            sb.AppendLine("PromptFileName=" + (PromptFileName ? "true" : "false"));
            sb.AppendLine("Dpi=" + Dpi);
            sb.AppendLine("JpgQuality=" + JpgQuality);
            sb.AppendLine("TiffCompression=" + TiffCompression.ToString());
            sb.AppendLine("PngTransparentBackground=" + (PngTransparentBackground ? "true" : "false"));
            sb.AppendLine("ShowSuccessMessage=" + (ShowSuccessMessage ? "true" : "false"));
            sb.AppendLine("RevealInExplorer=" + (RevealInExplorer ? "true" : "false"));

            File.WriteAllText(filePath, sb.ToString(), new UTF8Encoding(false));
        }
    }
}
