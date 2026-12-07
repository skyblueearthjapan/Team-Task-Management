using System;
using System.IO;
using System.Reflection;

namespace TeamTask
{
    /// <summary>Fixed places on the PC. Data lives in %LOCALAPPDATA%\TeamTask, the program in %LOCALAPPDATA%\Programs\TeamTask\app.</summary>
    public static class AppPaths
    {
        public const string DefaultBaseUrl = "https://task.lineworks-local.net";

        public static readonly string LocalAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        public static readonly string DataDir = Path.Combine(LocalAppData, "TeamTask");
        public static readonly string LogDir = Path.Combine(DataDir, "logs");
        public static readonly string WebViewDir = Path.Combine(DataDir, "WebView2");
        public static readonly string UpdateDir = Path.Combine(DataDir, "update");
        public static readonly string DeviceFile = Path.Combine(DataDir, "device.dat");
        public static readonly string JournalFile = Path.Combine(DataDir, "journal.jsonl");
        public static readonly string SettingsFile = Path.Combine(DataDir, "settings.json");
        public static readonly string StateFile = Path.Combine(DataDir, "state.json");

        /// <summary>Install root used by TeamTask-Setup.cmd. Self-update only runs when the exe is in InstallRoot\app.</summary>
        public static readonly string InstallRoot = Path.Combine(LocalAppData, "Programs", "TeamTask");
        public static readonly string InstallAppDir = Path.Combine(InstallRoot, "app");

        public static string ExePath => Assembly.GetEntryAssembly()?.Location ?? Assembly.GetExecutingAssembly().Location;

        public static Version CurrentVersion => Assembly.GetExecutingAssembly().GetName().Version;

        public static string CurrentVersionText
        {
            get { var v = CurrentVersion; return v.Major + "." + v.Minor + "." + Math.Max(0, v.Build); }
        }

        public static void EnsureDataDir()
        {
            Directory.CreateDirectory(DataDir);
            Directory.CreateDirectory(LogDir);
        }
    }
}
