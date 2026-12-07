using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace TeamTask
{
    /// <summary>
    /// Self-update from the heartbeat answer (spec section 5): download the zip, check its SHA-256, extract it to
    /// InstallRoot\app-new-{version}, check that the new exe is signed by the same certificate as the running one,
    /// then a small cmd swaps the folders after this process exits and starts the new version.
    /// </summary>
    public sealed class Updater
    {
        private readonly ApiClient _api;
        private string _failedVersion;
        private DateTime _failedAt;

        public Updater(ApiClient api) { _api = api; }

        /// <summary>True when this exe runs from the place the setup installs to (otherwise it is a test copy and never updates).</summary>
        public static bool IsInstalledCopy() =>
            string.Equals(Path.GetDirectoryName(Path.GetFullPath(AppPaths.ExePath)).TrimEnd('\\'), AppPaths.InstallAppDir.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase);

        /// <summary>Prepares the update. Returns the swap script path when the app should now exit, else null.</summary>
        public async Task<string> PrepareAsync(string latestVersion, string updateUrl, string updateSha256, CancellationToken ct)
        {
            if (!UpdateVerifier.IsNewer(latestVersion, AppPaths.CurrentVersion)) return null;
            if (string.IsNullOrWhiteSpace(updateUrl) || string.IsNullOrWhiteSpace(updateSha256)) return null;
            if (!IsInstalledCopy()) return null;
            if (_failedVersion == latestVersion && DateTime.Now - _failedAt < TimeSpan.FromHours(6)) return null;

            var version = latestVersion.Trim();
            foreach (var ch in version)
            {
                if (!char.IsDigit(ch) && ch != '.') { Log.Warn("Update ignored: bad version text."); return null; }
            }

            var url = _api.Resolve(updateUrl.Trim());
            var baseUri = new Uri(_api.BaseUrl);
            if (url.Scheme != baseUri.Scheme || !string.Equals(url.Host, baseUri.Host, StringComparison.OrdinalIgnoreCase) || url.Port != baseUri.Port)
            {
                Log.Warn("Update ignored: updateUrl is not on the app's server.");
                return null;
            }

            try
            {
                Log.Info("Update " + AppPaths.CurrentVersionText + " -> " + version + ": downloading.");
                Directory.CreateDirectory(AppPaths.UpdateDir);
                var zip = Path.Combine(AppPaths.UpdateDir, "TeamTask-" + version + ".zip");
                await _api.DownloadAsync(url, zip, ct).ConfigureAwait(false);
                if (!UpdateVerifier.Sha256Matches(zip, updateSha256)) throw new InvalidDataException("SHA-256 does not match.");

                var staged = Path.Combine(AppPaths.InstallRoot, "app-new-" + version);
                if (Directory.Exists(staged)) Directory.Delete(staged, true);
                UpdateVerifier.SafeExtract(zip, staged);
                File.Delete(zip);

                var newExe = Path.Combine(staged, "TeamTask.exe");
                if (!File.Exists(newExe)) throw new InvalidDataException("TeamTask.exe is missing in the zip.");
                if (!UpdateVerifier.IsSameSignerAndTrusted(newExe, AppPaths.ExePath, out var reason))
                {
                    Directory.Delete(staged, true);
                    throw new InvalidDataException("Signature check failed: " + reason);
                }

                Log.Info("Update " + version + " is ready; the app restarts.");
                return WriteSwapScript(version);
            }
            catch (Exception ex) when (!(ex is OperationCanceledException))
            {
                _failedVersion = latestVersion;
                _failedAt = DateTime.Now;
                Log.Error("Update " + version + " failed", ex);
                return null;
            }
        }

        /// <summary>Starts the swap script (hidden). The caller exits right after.</summary>
        public static void LaunchSwap(string script, bool startMinimized)
        {
            var psi = new ProcessStartInfo("cmd.exe", "/d /c \"\"" + script + "\" " + (startMinimized ? "--minimized" : "--updated") + "\"")
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                WorkingDirectory = AppPaths.DataDir,
            };
            Process.Start(psi)?.Dispose();
        }

        /// <summary>The script names folders through %LOCALAPPDATA% so it stays ASCII whatever the user name is.</summary>
        private static string WriteSwapScript(string version)
        {
            var pid = Process.GetCurrentProcess().Id;
            var sb = new StringBuilder();
            sb.AppendLine("@echo off");
            sb.AppendLine("setlocal");
            sb.AppendLine("set \"ROOT=%LOCALAPPDATA%\\Programs\\TeamTask\"");
            sb.AppendLine("set \"NEW=%ROOT%\\app-new-" + version + "\"");
            sb.AppendLine("set /a N=0");
            sb.AppendLine(":wait");
            sb.AppendLine("tasklist /FI \"PID eq " + pid + "\" /NH 2>nul | find \" " + pid + " \" >nul");
            sb.AppendLine("if errorlevel 1 goto gone");
            sb.AppendLine("set /a N+=1");
            sb.AppendLine("if %N% GEQ 60 goto gone");
            sb.AppendLine("ping -n 2 127.0.0.1 >nul");
            sb.AppendLine("goto wait");
            sb.AppendLine(":gone");
            sb.AppendLine("if exist \"%ROOT%\\app-old\" rmdir /s /q \"%ROOT%\\app-old\"");
            sb.AppendLine("set /a M=0");
            sb.AppendLine(":move");
            sb.AppendLine("move \"%ROOT%\\app\" \"%ROOT%\\app-old\" >nul 2>&1");
            sb.AppendLine("if not errorlevel 1 goto moved");
            sb.AppendLine("set /a M+=1");
            sb.AppendLine("if %M% GEQ 30 goto start");
            sb.AppendLine("ping -n 2 127.0.0.1 >nul");
            sb.AppendLine("goto move");
            sb.AppendLine(":moved");
            sb.AppendLine("move \"%NEW%\" \"%ROOT%\\app\" >nul 2>&1");
            sb.AppendLine("if errorlevel 1 move \"%ROOT%\\app-old\" \"%ROOT%\\app\" >nul 2>&1");
            sb.AppendLine(":start");
            sb.AppendLine("start \"\" \"%ROOT%\\app\\TeamTask.exe\" %1");
            sb.AppendLine("if exist \"%ROOT%\\app-old\" rmdir /s /q \"%ROOT%\\app-old\"");
            var path = Path.Combine(AppPaths.DataDir, "update-swap.cmd");
            File.WriteAllText(path, sb.ToString().Replace("\r\n", "\n").Replace("\n", "\r\n"), Encoding.ASCII);
            return path;
        }
    }
}
