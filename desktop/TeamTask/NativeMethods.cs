using System;
using System.Runtime.InteropServices;

namespace TeamTask
{
    internal static class NativeMethods
    {
        public const int AsfwAny = -1;

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool AllowSetForegroundWindow(int processId);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetForegroundWindow(IntPtr hWnd);

        // ---- WinVerifyTrust (Authenticode check of a file) ----

        public static readonly Guid WintrustActionGenericVerifyV2 = new Guid("00AAC56B-CD44-11d0-8CC2-00C04FC295EE");
        public const uint WtdUiNone = 2;
        public const uint WtdRevokeNone = 0;
        public const uint WtdChoiceFile = 1;
        public const uint WtdStateActionVerify = 1;
        public const uint WtdStateActionClose = 2;
        public const uint WtdCacheOnlyUrlRetrieval = 0x1000;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public sealed class WinTrustFileInfo
        {
            public uint cbStruct = (uint)Marshal.SizeOf(typeof(WinTrustFileInfo));
            public string pcwszFilePath;
            public IntPtr hFile = IntPtr.Zero;
            public IntPtr pgKnownSubject = IntPtr.Zero;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public sealed class WinTrustData
        {
            public uint cbStruct = (uint)Marshal.SizeOf(typeof(WinTrustData));
            public IntPtr pPolicyCallbackData = IntPtr.Zero;
            public IntPtr pSIPClientData = IntPtr.Zero;
            public uint dwUIChoice = WtdUiNone;
            public uint fdwRevocationChecks = WtdRevokeNone;
            public uint dwUnionChoice = WtdChoiceFile;
            public IntPtr pFile;
            public uint dwStateAction = WtdStateActionVerify;
            public IntPtr hWVTStateData = IntPtr.Zero;
            public string pwszURLReference;
            public uint dwProvFlags = WtdCacheOnlyUrlRetrieval;
            public uint dwUIContext;
            public IntPtr pSignatureSettings = IntPtr.Zero;
        }

        [DllImport("wintrust.dll", CharSet = CharSet.Unicode)]
        public static extern int WinVerifyTrust(IntPtr hwnd, [MarshalAs(UnmanagedType.LPStruct)] Guid pgActionID, WinTrustData pWVTData);
    }
}
