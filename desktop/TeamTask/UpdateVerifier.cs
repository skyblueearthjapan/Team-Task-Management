using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace TeamTask
{
    /// <summary>Pure checks used before an update is installed (tested in TeamTask.Tests).</summary>
    public static class UpdateVerifier
    {
        /// <summary>True when <paramref name="latest"/> is a valid version newer than <paramref name="current"/>.</summary>
        public static bool IsNewer(string latest, Version current)
        {
            if (string.IsNullOrWhiteSpace(latest) || !Version.TryParse(latest.Trim(), out var v)) return false;
            return Normalize(v) > Normalize(current);
        }

        private static Version Normalize(Version v) =>
            new Version(v.Major, v.Minor, Math.Max(0, v.Build), Math.Max(0, v.Revision));

        public static string Sha256Hex(string path)
        {
            using (var sha = SHA256.Create())
            using (var fs = File.OpenRead(path))
            {
                var hash = sha.ComputeHash(fs);
                return BitConverter.ToString(hash).Replace("-", string.Empty).ToLowerInvariant();
            }
        }

        /// <summary>Compares the file's SHA-256 with the expected hex (case and surrounding blanks ignored).</summary>
        public static bool Sha256Matches(string path, string expectedHex)
        {
            if (string.IsNullOrWhiteSpace(expectedHex)) return false;
            var expected = expectedHex.Trim().Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries)[0];
            if (expected.Length != 64) return false;
            return string.Equals(Sha256Hex(path), expected, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>Thumbprint of the Authenticode signer, or null when the file is not signed.</summary>
        public static string SignerThumbprint(string path)
        {
            try
            {
                using (var cert = new X509Certificate2(X509Certificate.CreateFromSignedFile(path)))
                {
                    return cert.Thumbprint;
                }
            }
            catch (CryptographicException)
            {
                return null;
            }
        }

        /// <summary>WinVerifyTrust: the signature is intact and chains to a trusted root (no revocation check, no UI).</summary>
        public static bool IsSignatureTrusted(string path)
        {
            var file = new NativeMethods.WinTrustFileInfo { pcwszFilePath = Path.GetFullPath(path) };
            var filePtr = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(NativeMethods.WinTrustFileInfo)));
            try
            {
                Marshal.StructureToPtr(file, filePtr, false);
                var data = new NativeMethods.WinTrustData { pFile = filePtr };
                var result = NativeMethods.WinVerifyTrust(IntPtr.Zero, NativeMethods.WintrustActionGenericVerifyV2, data);
                data.dwStateAction = NativeMethods.WtdStateActionClose;
                NativeMethods.WinVerifyTrust(IntPtr.Zero, NativeMethods.WintrustActionGenericVerifyV2, data);
                return result == 0;
            }
            finally
            {
                Marshal.DestroyStructure(filePtr, typeof(NativeMethods.WinTrustFileInfo));
                Marshal.FreeHGlobal(filePtr);
            }
        }

        /// <summary>
        /// The new exe may replace the running one only when its signature is trusted and made with the same
        /// certificate (same thumbprint) as the running exe. An unsigned running exe never self-updates.
        /// </summary>
        public static bool IsSameSignerAndTrusted(string candidateExe, string currentExe, out string reason)
        {
            var current = SignerThumbprint(currentExe);
            if (current == null) { reason = "running exe is not signed"; return false; }
            var candidate = SignerThumbprint(candidateExe);
            if (candidate == null) { reason = "new exe is not signed"; return false; }
            if (!string.Equals(current, candidate, StringComparison.OrdinalIgnoreCase)) { reason = "signer differs"; return false; }
            if (!IsSignatureTrusted(candidateExe)) { reason = "signature is not valid or not trusted"; return false; }
            reason = null;
            return true;
        }

        /// <summary>The only files a package may hold (all at the top level, all required).</summary>
        public static readonly string[] PackageFiles =
        {
            "TeamTask.exe",
            "TeamTask.exe.config",
            "Microsoft.Web.WebView2.Core.dll",
            "Microsoft.Web.WebView2.WinForms.dll",
            "WebView2Loader.dll",
        };

        private static readonly string[] MicrosoftFiles =
        {
            "Microsoft.Web.WebView2.Core.dll",
            "Microsoft.Web.WebView2.WinForms.dll",
            "WebView2Loader.dll",
        };

        /// <summary>Subject of the Authenticode signer certificate, or null when the file is not signed.</summary>
        public static string SignerSubject(string path)
        {
            try
            {
                using (var cert = new X509Certificate2(X509Certificate.CreateFromSignedFile(path)))
                {
                    return cert.Subject;
                }
            }
            catch (CryptographicException)
            {
                return null;
            }
        }

        /// <summary>True when one RDN of the subject is exactly O=Microsoft Corporation.</summary>
        public static bool IsMicrosoftSubject(string subject)
        {
            if (string.IsNullOrEmpty(subject)) return false;
            string[] lines;
            try { lines = new X500DistinguishedName(subject).Format(true).Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries); }
            catch (CryptographicException) { return false; }
            foreach (var rdn in lines)
            {
                if (string.Equals(rdn.Trim(), "O=Microsoft Corporation", StringComparison.Ordinal)) return true;
            }
            return false;
        }

        /// <summary>
        /// The new exe's FileVersion must be exactly the version the server announced, and newer than the running one
        /// (no downgrade).
        /// </summary>
        public static bool IsExpectedVersion(string fileVersion, string latestVersion, Version current, out string reason)
        {
            if (string.IsNullOrWhiteSpace(fileVersion) || !Version.TryParse(fileVersion.Trim(), out var file)) { reason = "new exe has no file version"; return false; }
            if (string.IsNullOrWhiteSpace(latestVersion) || !Version.TryParse(latestVersion.Trim(), out var latest)) { reason = "bad latestVersion"; return false; }
            if (Normalize(file) != Normalize(latest)) { reason = "new exe version " + file + " is not " + latest; return false; }
            if (!(Normalize(file) > Normalize(current))) { reason = "new exe version " + file + " is not newer than " + current; return false; }
            reason = null;
            return true;
        }

        /// <summary>
        /// Checks every file of an extracted package before it replaces the app: exactly the expected file names and
        /// nothing else; TeamTask.exe.config byte-identical to the one built with this exe; the WebView2 files signed
        /// by Microsoft; TeamTask.exe signed by the same certificate as <paramref name="currentExe"/> and carrying
        /// exactly <paramref name="latestVersion"/>, newer than <paramref name="currentVersion"/>.
        /// </summary>
        public static bool VerifyPackage(string dir, string currentExe, string latestVersion, Version currentVersion, out string reason)
        {
            var root = Path.GetFullPath(dir).TrimEnd('\\');
            if (Directory.GetDirectories(root).Length > 0) { reason = "unexpected folder in the package"; return false; }
            var found = Directory.GetFiles(root);
            foreach (var f in found)
            {
                if (Array.IndexOf(PackageFiles, Path.GetFileName(f)) < 0) { reason = "unexpected file " + Path.GetFileName(f); return false; }
            }
            foreach (var name in PackageFiles)
            {
                if (!File.Exists(Path.Combine(root, name))) { reason = "missing " + name; return false; }
            }
            if (found.Length != PackageFiles.Length) { reason = "unexpected files in the package"; return false; }

            if (!string.Equals(Sha256Hex(Path.Combine(root, "TeamTask.exe.config")), BuildInfo.ConfigSha256, StringComparison.OrdinalIgnoreCase))
            {
                reason = "TeamTask.exe.config differs from the built one";
                return false;
            }

            foreach (var name in MicrosoftFiles)
            {
                var path = Path.Combine(root, name);
                var subject = SignerSubject(path);
                if (subject == null) { reason = name + " is not signed"; return false; }
                if (!IsMicrosoftSubject(subject)) { reason = name + " is not signed by Microsoft"; return false; }
                if (!IsSignatureTrusted(path)) { reason = name + " signature is not valid or not trusted"; return false; }
            }

            var exe = Path.Combine(root, "TeamTask.exe");
            if (!IsSameSignerAndTrusted(exe, currentExe, out reason)) return false;
            return IsExpectedVersion(FileVersionInfo.GetVersionInfo(exe).FileVersion, latestVersion, currentVersion, out reason);
        }

        /// <summary>Extracts a zip to <paramref name="targetDir"/>, refusing entries that would land outside it.</summary>
        public static void SafeExtract(string zipPath, string targetDir)
        {
            var root = Path.GetFullPath(targetDir).TrimEnd('\\') + "\\";
            Directory.CreateDirectory(root);
            using (var zip = System.IO.Compression.ZipFile.OpenRead(zipPath))
            {
                foreach (var entry in zip.Entries)
                {
                    var dest = Path.GetFullPath(Path.Combine(root, entry.FullName));
                    if (!dest.StartsWith(root, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("zip entry outside the target: " + entry.FullName);
                    if (entry.FullName.EndsWith("/", StringComparison.Ordinal) || entry.FullName.EndsWith("\\", StringComparison.Ordinal))
                    {
                        Directory.CreateDirectory(dest);
                        continue;
                    }
                    Directory.CreateDirectory(Path.GetDirectoryName(dest));
                    System.IO.Compression.ZipFileExtensions.ExtractToFile(entry, dest, true);
                }
            }
        }
    }
}
