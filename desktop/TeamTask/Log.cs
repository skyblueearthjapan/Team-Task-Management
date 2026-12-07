using System;
using System.Globalization;
using System.IO;
using System.Text;

namespace TeamTask
{
    /// <summary>Daily text log in %LOCALAPPDATA%\TeamTask\logs, kept 14 days. Never write tokens, mail bodies or addresses here.</summary>
    public static class Log
    {
        private static readonly object Gate = new object();
        private const int KeepDays = 14;

        public static void Info(string message) => Write("INFO", message);
        public static void Warn(string message) => Write("WARN", message);
        public static void Error(string message, Exception ex = null) =>
            Write("ERROR", ex == null ? message : message + " | " + ex.GetType().Name + ": " + ex.Message);

        private static void Write(string level, string message)
        {
            try
            {
                var now = DateTime.Now;
                var line = now.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture) + " [" + level + "] " + message + Environment.NewLine;
                lock (Gate)
                {
                    Directory.CreateDirectory(AppPaths.LogDir);
                    File.AppendAllText(Path.Combine(AppPaths.LogDir, "teamtask-" + now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + ".log"), line, Encoding.UTF8);
                }
            }
            catch (Exception)
            {
                // Logging must never break the app.
            }
        }

        public static void Prune()
        {
            try
            {
                var limit = DateTime.Now.AddDays(-KeepDays);
                foreach (var f in Directory.GetFiles(AppPaths.LogDir, "teamtask-*.log"))
                {
                    if (File.GetLastWriteTime(f) < limit) File.Delete(f);
                }
            }
            catch (Exception)
            {
                // Best effort.
            }
        }
    }
}
