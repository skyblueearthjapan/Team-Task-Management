using System;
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
