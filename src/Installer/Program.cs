using System;
using System.Windows.Forms;

namespace VisioQuickExport.Setup
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            bool silent = false;
            bool uninstall = false;
            bool keepSettings = false;

            for (int i = 0; i < args.Length; i++)
            {
                string arg = (args[i] ?? "").Trim();
                if (string.Equals(arg, "/S", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(arg, "--silent", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(arg, "-silent", StringComparison.OrdinalIgnoreCase))
                {
                    silent = true;
                }
                else if (string.Equals(arg, "--uninstall", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(arg, "/uninstall", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(arg, "-uninstall", StringComparison.OrdinalIgnoreCase))
                {
                    uninstall = true;
                }
                else if (string.Equals(arg, "--keep-settings", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(arg, "/keep-settings", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(arg, "-keep-settings", StringComparison.OrdinalIgnoreCase))
                {
                    keepSettings = true;
                }
            }

            if (silent)
            {
                OperationResult result = uninstall
                    ? InstallerEngine.Uninstall(keepSettings)
                    : InstallerEngine.Install();
                if (result.Success && uninstall)
                {
                    InstallerEngine.ScheduleSelfDelete(result);
                }
                return result.ExitCode;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            SetupForm form = new SetupForm(uninstall, keepSettings);
            Application.Run(form);
            if (form.PendingSelfDelete != null)
            {
                InstallerEngine.ScheduleSelfDelete(form.PendingSelfDelete);
            }
            return form.ExitCode;
        }
    }
}
