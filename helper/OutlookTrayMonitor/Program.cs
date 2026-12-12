using System.Diagnostics;

namespace OutlookTrayMonitor;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        Application.SetHighDpiMode(HighDpiMode.SystemAware);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        EnsureStartupShortcut();

        Application.Run(new TrayApplicationContext());
    }

    /// <summary>
    /// Creates a Startup-folder shortcut on first run so the monitor launches
    /// automatically on login, without needing an installer. Idempotent - does
    /// nothing once the shortcut already exists.
    /// </summary>
    private static void EnsureStartupShortcut()
    {
        try
        {
            var startupFolder = Environment.GetFolderPath(Environment.SpecialFolder.Startup);
            var shortcutPath = Path.Combine(startupFolder, "Outlook Tray Monitor.lnk");
            if (File.Exists(shortcutPath)) return;

            var exePath = Process.GetCurrentProcess().MainModule?.FileName
                ?? throw new InvalidOperationException("Could not determine executable path.");

            var shellType = Type.GetTypeFromProgID("WScript.Shell")
                ?? throw new InvalidOperationException("WScript.Shell COM server is not available.");
            dynamic shell = Activator.CreateInstance(shellType)!;
            dynamic shortcut = shell.CreateShortcut(shortcutPath);
            shortcut.TargetPath = exePath;
            shortcut.WorkingDirectory = Path.GetDirectoryName(exePath);
            shortcut.Description = "Outlook Tray Monitor";
            shortcut.Save();
        }
        catch
        {
            // Non-fatal - the app still runs fine without auto-start, it just
            // won't relaunch on the next login.
        }
    }
}
