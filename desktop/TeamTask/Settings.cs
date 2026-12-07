using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace TeamTask
{
    /// <summary>
    /// settings.json: written by people only for testing ({"baseUrl":"https://..."}).
    /// state.json: written by the app (registered name and email, window place). Neither holds a secret.
    /// </summary>
    public sealed class AppState
    {
        public string UserName { get; set; }
        public string UserEmail { get; set; }
        public int[] Bounds { get; set; }   // x, y, width, height
        public bool Maximized { get; set; }
        public bool TrayNoticeShown { get; set; }

        public static string LoadBaseUrl()
        {
            try
            {
                if (File.Exists(AppPaths.SettingsFile))
                {
                    var o = Json.ParseObject(File.ReadAllText(AppPaths.SettingsFile, Encoding.UTF8));
                    var url = Json.Str(o, "baseUrl");
                    if (!string.IsNullOrWhiteSpace(url) && Uri.TryCreate(url.Trim(), UriKind.Absolute, out var u)
                        && (u.Scheme == Uri.UriSchemeHttps || u.Scheme == Uri.UriSchemeHttp))
                    {
                        return u.GetLeftPart(UriPartial.Authority);
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Warn("settings.json could not be read: " + ex.Message);
            }
            return AppPaths.DefaultBaseUrl;
        }

        public static AppState Load()
        {
            var s = new AppState();
            try
            {
                if (!File.Exists(AppPaths.StateFile)) return s;
                var o = Json.ParseObject(File.ReadAllText(AppPaths.StateFile, Encoding.UTF8));
                if (o == null) return s;
                s.UserName = Json.Str(o, "userName");
                s.UserEmail = Json.Str(o, "userEmail");
                s.Maximized = Json.Bool(o, "maximized") ?? false;
                s.TrayNoticeShown = Json.Bool(o, "trayNoticeShown") ?? false;
                if (o.TryGetValue("bounds", out var b) && b is object[] arr && arr.Length == 4)
                {
                    s.Bounds = new[] { Convert.ToInt32(arr[0]), Convert.ToInt32(arr[1]), Convert.ToInt32(arr[2]), Convert.ToInt32(arr[3]) };
                }
            }
            catch (Exception ex)
            {
                Log.Warn("state.json could not be read: " + ex.Message);
            }
            return s;
        }

        public void Save()
        {
            try
            {
                var o = new Dictionary<string, object>
                {
                    ["userName"] = UserName,
                    ["userEmail"] = UserEmail,
                    ["bounds"] = Bounds,
                    ["maximized"] = Maximized,
                    ["trayNoticeShown"] = TrayNoticeShown,
                };
                Directory.CreateDirectory(AppPaths.DataDir);
                var tmp = AppPaths.StateFile + ".tmp";
                File.WriteAllText(tmp, Json.Serialize(o), new UTF8Encoding(false));
                if (File.Exists(AppPaths.StateFile)) File.Replace(tmp, AppPaths.StateFile, null);
                else File.Move(tmp, AppPaths.StateFile);
            }
            catch (Exception ex)
            {
                Log.Warn("state.json could not be saved: " + ex.Message);
            }
        }
    }

    /// <summary>The device token, kept with DPAPI (CurrentUser) in device.dat. Never logged.</summary>
    public static class DeviceStore
    {
        private static readonly byte[] Entropy = Encoding.UTF8.GetBytes("TeamTask.device.v1");

        public static string Load()
        {
            try
            {
                if (!File.Exists(AppPaths.DeviceFile)) return null;
                var plain = ProtectedData.Unprotect(File.ReadAllBytes(AppPaths.DeviceFile), Entropy, DataProtectionScope.CurrentUser);
                var token = Encoding.UTF8.GetString(plain);
                return string.IsNullOrWhiteSpace(token) ? null : token;
            }
            catch (CryptographicException)
            {
                Log.Warn("device.dat could not be decrypted (other user or broken); registration is needed again.");
                return null;
            }
        }

        public static void Save(string token)
        {
            Directory.CreateDirectory(AppPaths.DataDir);
            var data = ProtectedData.Protect(Encoding.UTF8.GetBytes(token), Entropy, DataProtectionScope.CurrentUser);
            File.WriteAllBytes(AppPaths.DeviceFile, data);
        }

        public static void Delete()
        {
            try { File.Delete(AppPaths.DeviceFile); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }
}
