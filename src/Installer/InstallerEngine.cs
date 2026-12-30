using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using Microsoft.Win32;

namespace VisioQuickExport.Setup
{
    public sealed class OperationResult
    {
        public bool Success;
        public int ExitCode;
        public string Message;
        public string SelfDeleteExePath;
        public string SelfDeleteDirectory;
        public bool RemoveSelfDeleteDirectory;
    }

    public static class InstallerEngine
    {
        public const string ProductName = "Visio 一键导出";
        public const string Publisher = "Visio Quick Export";
        public const string ProgId = "VisioQuickExport.Addin";
        public const string Clsid = "{8D6C2B1E-7A3F-4D0B-9E5C-5B2B9D4E7A10}";
        public const string ConnectClass = "VisioQuickExport.Connect";
        public const string AddinDllName = "VisioQuickExport.Addin.dll";
        public const string UninstallExeName = "Uninstall.exe";
        public const string SettingsFileName = "settings.ini";
        public const string EmbeddedAddinResource = "VisioQuickExport.Addin.dll";
        public const string AddinDescription = "一键按推荐配置导出选区或整页为 TIFF / PNG / JPG（支持自定义导出路径与分辨率）";
        private const string UninstallRegKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\VisioQuickExport";

        public static string GetInstallDir()
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "VisioQuickExport");
        }

        public static string GetVersion()
        {
            Assembly asm = typeof(InstallerEngine).Assembly;
            object[] attrs = asm.GetCustomAttributes(typeof(AssemblyInformationalVersionAttribute), false);
            if (attrs != null && attrs.Length > 0)
            {
                AssemblyInformationalVersionAttribute info = attrs[0] as AssemblyInformationalVersionAttribute;
                if (info != null && !string.IsNullOrEmpty(info.InformationalVersion))
                {
                    return info.InformationalVersion;
                }
            }
            Version v = asm.GetName().Version;
            if (v != null)
            {
                return string.Format("{0}.{1}.{2}", v.Major, v.Minor, v.Build);
            }
            return "1.0.0";
        }

        public static bool IsVisioRunning()
        {
            Process[] processes = Process.GetProcessesByName("VISIO");
            if (processes == null || processes.Length == 0)
            {
                return false;
            }
            for (int i = 0; i < processes.Length; i++)
            {
                processes[i].Dispose();
            }
            return true;
        }

        public static OperationResult Install()
        {
            try
            {
                if (IsVisioRunning())
                {
                    return Fail(2, "检测到 Microsoft Visio 正在运行，请关闭所有 Visio 窗口后重新安装。");
                }

                byte[] addinBytes = ReadEmbeddedAddin();
                string installDir = GetInstallDir();
                Directory.CreateDirectory(installDir);
                string targetDll = Path.Combine(installDir, AddinDllName);
                string targetUninstall = Path.Combine(installDir, UninstallExeName);
                string selfExe = GetSelfExePath();

                string tempDll = Path.Combine(Path.GetTempPath(), "vqe_addin_" + Guid.NewGuid().ToString("N") + ".dll");
                try
                {
                    File.WriteAllBytes(tempDll, addinBytes);
                    try
                    {
                        File.Copy(tempDll, targetDll, true);
                    }
                    catch (IOException) { return Fail(2, "无法覆盖 VisioQuickExport.Addin.dll：文件正被占用。请关闭所有 Visio 窗口后重试。"); }
                    catch (UnauthorizedAccessException) { return Fail(2, "无法写入 VisioQuickExport.Addin.dll：访问被拒绝或文件被占用。"); }
                }
                finally
                {
                    TryDeleteFile(tempDll);
                }

                if (!IsSamePath(selfExe, targetUninstall))
                {
                    try
                    {
                        File.Copy(selfExe, targetUninstall, true);
                    }
                    catch (IOException) { return Fail(2, "无法更新 Uninstall.exe：文件正被占用，请关闭正在运行的卸载程序后重试。"); }
                    catch (UnauthorizedAccessException) { return Fail(2, "无法写入 Uninstall.exe：访问被拒绝或文件被占用。"); }
                }

                EnsureSettingsFile(installDir);

                string asmFullName = AssemblyName.GetAssemblyName(targetDll).FullName;
                RegisterCom(targetDll, asmFullName);
                RegisterVisioAddin();
                RegisterUninstallEntry(installDir);

                return Ok("安装完成。重启 Microsoft Visio 后即可使用「一键导出」选项卡。");
            }
            catch (Exception ex)
            {
                return Fail(1, "安装失败：" + ex.Message);
            }
        }

        public static OperationResult Uninstall(bool keepSettings)
        {
            try
            {
                if (IsVisioRunning())
                {
                    return Fail(2, "检测到 Microsoft Visio 正在运行，请关闭所有 Visio 窗口后再卸载。");
                }

                string installDir = GetInstallDir();
                string selfExe = GetSelfExePath();
                string targetUninstall = Path.Combine(installDir, UninstallExeName);
                bool selfInsideInstallDir = IsSamePath(selfExe, targetUninstall);
                string settingsPath = Path.Combine(installDir, SettingsFileName);

                if (Directory.Exists(installDir))
                {
                    string targetDll = Path.Combine(installDir, AddinDllName);
                    if (File.Exists(targetDll))
                    {
                        try
                        {
                            File.SetAttributes(targetDll, FileAttributes.Normal);
                            File.Delete(targetDll);
                        }
                        catch (IOException) { return Fail(2, "无法删除 VisioQuickExport.Addin.dll：文件正被占用，请关闭所有 Visio 窗口后重试。"); }
                        catch (UnauthorizedAccessException) { return Fail(2, "无法删除 VisioQuickExport.Addin.dll：访问被拒绝。"); }
                    }

                    string[] files = Directory.GetFiles(installDir);
                    for (int i = 0; i < files.Length; i++)
                    {
                        string file = files[i];
                        if (selfInsideInstallDir && IsSamePath(file, selfExe)) continue;
                        if (keepSettings && IsSamePath(file, settingsPath)) continue;
                        try
                        {
                            File.SetAttributes(file, FileAttributes.Normal);
                            File.Delete(file);
                        }
                        catch (IOException) { return Fail(2, "无法删除文件 " + Path.GetFileName(file) + "：文件正被占用，请关闭相关程序后重试。"); }
                        catch (UnauthorizedAccessException) { return Fail(2, "无法删除文件 " + Path.GetFileName(file) + "：访问被拒绝。"); }
                    }

                    string[] subDirs = Directory.GetDirectories(installDir);
                    for (int i = 0; i < subDirs.Length; i++)
                    {
                        try
                        {
                            Directory.Delete(subDirs[i], true);
                        }
                        catch (IOException) { return Fail(2, "无法删除目录 " + Path.GetFileName(subDirs[i]) + "：目录正被占用。"); }
                        catch (UnauthorizedAccessException) { return Fail(2, "无法删除目录 " + Path.GetFileName(subDirs[i]) + "：访问被拒绝。"); }
                    }
                }

                DeleteRegistryKey(@"Software\Microsoft\Visio\Addins\" + ProgId);
                DeleteRegistryKey(@"Software\Classes\" + ProgId);
                DeleteRegistryKey(@"Software\Classes\CLSID\" + Clsid);
                DeleteRegistryKey(UninstallRegKey);

                bool settingsKept = keepSettings && File.Exists(settingsPath);
                string message = settingsKept
                    ? "卸载完成。已保留 settings.ini 配置文件。"
                    : "卸载完成。";

                OperationResult result = Ok(message);
                if (selfInsideInstallDir)
                {
                    result.SelfDeleteExePath = selfExe;
                    if (!settingsKept)
                    {
                        result.SelfDeleteDirectory = installDir;
                        result.RemoveSelfDeleteDirectory = true;
                    }
                    return result;
                }

                if (Directory.Exists(installDir) && !settingsKept)
                {
                    try
                    {
                        Directory.Delete(installDir, true);
                    }
                    catch (IOException) { return Fail(2, "无法删除安装目录：文件正被占用。"); }
                    catch (UnauthorizedAccessException) { return Fail(2, "无法删除安装目录：访问被拒绝。"); }
                }
                return result;
            }
            catch (Exception ex)
            {
                return Fail(1, "卸载失败：" + ex.Message);
            }
        }

        public static void ScheduleSelfDelete(OperationResult result)
        {
            if (result == null || string.IsNullOrEmpty(result.SelfDeleteExePath))
            {
                return;
            }
            StringBuilder cmd = new StringBuilder();
            cmd.Append("/c ping 127.0.0.1 -n 3 >nul & del /f /q \"");
            cmd.Append(result.SelfDeleteExePath);
            cmd.Append("\"");
            if (result.RemoveSelfDeleteDirectory && !string.IsNullOrEmpty(result.SelfDeleteDirectory))
            {
                cmd.Append(" & rmdir \"");
                cmd.Append(result.SelfDeleteDirectory);
                cmd.Append("\"");
            }
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo("cmd.exe", cmd.ToString());
                psi.CreateNoWindow = true;
                psi.UseShellExecute = false;
                psi.WindowStyle = ProcessWindowStyle.Hidden;
                Process.Start(psi);
            }
            catch (Exception)
            {
                // 后台删除命令启动失败不影响已完成的卸载结果
            }
        }

        private static string GetSelfExePath()
        {
            return Path.GetFullPath(Process.GetCurrentProcess().MainModule.FileName);
        }

        private static bool IsSamePath(string a, string b)
        {
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return false;
            return string.Equals(Path.GetFullPath(a).TrimEnd('\\'), Path.GetFullPath(b).TrimEnd('\\'), StringComparison.OrdinalIgnoreCase);
        }

        private static byte[] ReadEmbeddedAddin()
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream s = asm.GetManifestResourceStream(EmbeddedAddinResource))
            {
                if (s == null)
                {
                    throw new InvalidOperationException("安装程序缺少内嵌资源 VisioQuickExport.Addin.dll。");
                }
                using (MemoryStream ms = new MemoryStream())
                {
                    s.CopyTo(ms);
                    return ms.ToArray();
                }
            }
        }

        private static void EnsureSettingsFile(string installDir)
        {
            string settingsPath = Path.Combine(installDir, SettingsFileName);
            if (File.Exists(settingsPath))
            {
                return;
            }
            string desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            if (string.IsNullOrEmpty(desktop))
            {
                string profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                desktop = Path.Combine(profile, "Desktop");
            }
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("# VisioQuickExport Configuration");
            sb.AppendLine("PathMode=FixedFolder");
            sb.AppendLine("OutputFolder=" + desktop);
            sb.AppendLine("PromptFileName=true");
            sb.AppendLine("Dpi=600");
            sb.AppendLine("JpgQuality=95");
            sb.AppendLine("TiffCompression=LZW");
            sb.AppendLine("PngTransparentBackground=false");
            sb.AppendLine("ShowSuccessMessage=true");
            sb.AppendLine("RevealInExplorer=false");
            File.WriteAllText(settingsPath, sb.ToString(), new UTF8Encoding(false));
        }

        private static void RegisterCom(string targetDll, string asmFullName)
        {
            string codeBase = "file:///" + targetDll.Replace('\\', '/');
            using (RegistryKey progKey = Registry.CurrentUser.CreateSubKey(@"Software\Classes\" + ProgId))
            {
                progKey.SetValue(null, ProgId, RegistryValueKind.String);
                using (RegistryKey clsidRef = progKey.CreateSubKey("CLSID"))
                {
                    clsidRef.SetValue(null, Clsid, RegistryValueKind.String);
                }
            }
            using (RegistryKey clsKey = Registry.CurrentUser.CreateSubKey(@"Software\Classes\CLSID\" + Clsid))
            {
                clsKey.SetValue(null, ProgId, RegistryValueKind.String);
                using (RegistryKey progIdKey = clsKey.CreateSubKey("ProgId"))
                {
                    progIdKey.SetValue(null, ProgId, RegistryValueKind.String);
                }
                using (RegistryKey inproc = clsKey.CreateSubKey("InprocServer32"))
                {
                    inproc.SetValue(null, "mscoree.dll", RegistryValueKind.String);
                    inproc.SetValue("ThreadingModel", "Both", RegistryValueKind.String);
                    inproc.SetValue("Class", ConnectClass, RegistryValueKind.String);
                    inproc.SetValue("Assembly", asmFullName, RegistryValueKind.String);
                    inproc.SetValue("RuntimeVersion", "v4.0.30319", RegistryValueKind.String);
                    inproc.SetValue("CodeBase", codeBase, RegistryValueKind.String);
                }
            }
        }

        private static void RegisterVisioAddin()
        {
            using (RegistryKey addin = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Visio\Addins\" + ProgId))
            {
                addin.SetValue("FriendlyName", ProductName, RegistryValueKind.String);
                addin.SetValue("Description", AddinDescription, RegistryValueKind.String);
                addin.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                addin.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
            }
        }

        private static void RegisterUninstallEntry(string installDir)
        {
            string uninstallExe = Path.Combine(installDir, UninstallExeName);
            string quoted = "\"" + uninstallExe + "\"";
            long sizeKb = (GetDirectorySize(installDir) + 512L) / 1024L;
            if (sizeKb < 1L) sizeKb = 1L;
            if (sizeKb > int.MaxValue) sizeKb = int.MaxValue;

            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(UninstallRegKey))
            {
                key.SetValue("DisplayName", ProductName, RegistryValueKind.String);
                key.SetValue("DisplayVersion", GetVersion(), RegistryValueKind.String);
                key.SetValue("Publisher", Publisher, RegistryValueKind.String);
                key.SetValue("InstallLocation", installDir, RegistryValueKind.String);
                key.SetValue("UninstallString", quoted + " --uninstall", RegistryValueKind.String);
                key.SetValue("QuietUninstallString", quoted + " --uninstall --silent", RegistryValueKind.String);
                key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                key.SetValue("EstimatedSize", (int)sizeKb, RegistryValueKind.DWord);
            }
        }

        private static long GetDirectorySize(string dir)
        {
            long total = 0;
            if (!Directory.Exists(dir)) return 0;
            string[] files = Directory.GetFiles(dir, "*", SearchOption.AllDirectories);
            for (int i = 0; i < files.Length; i++)
            {
                try
                {
                    total += new FileInfo(files[i]).Length;
                }
                catch (IOException)
                {
                }
            }
            return total;
        }

        private static void DeleteRegistryKey(string subKey)
        {
            try
            {
                Registry.CurrentUser.DeleteSubKeyTree(subKey, false);
            }
            catch (ArgumentException)
            {
            }
        }

        private static void TryDeleteFile(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.SetAttributes(path, FileAttributes.Normal);
                    File.Delete(path);
                }
            }
            catch (Exception)
            {
            }
        }

        private static OperationResult Ok(string message)
        {
            OperationResult r = new OperationResult();
            r.Success = true;
            r.ExitCode = 0;
            r.Message = message;
            return r;
        }

        private static OperationResult Fail(int exitCode, string message)
        {
            OperationResult r = new OperationResult();
            r.Success = false;
            r.ExitCode = exitCode;
            r.Message = message;
            return r;
        }
    }
}
