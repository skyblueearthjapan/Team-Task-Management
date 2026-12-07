using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using TeamTask;

namespace TeamTask.Tests
{
    /// <summary>
    /// Tests for the journal and the update checks (pure logic; Outlook and the network are not used).
    /// Set TEAMTASK_SIGNED_EXE to a signed TeamTask.exe to also check the signer comparison on a real signature.
    /// </summary>
    internal static class Program
    {
        private static int _failed;
        private static int _passed;
        private static string _tmp;

        private static int Main()
        {
            _tmp = Path.Combine(Path.GetTempPath(), "TeamTaskTests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_tmp);
            try
            {
                Run("journal: crash after CALLING is reported as uncertain, never redone", JournalCallingIsUncertain);
                Run("journal: crash after PREPARED is reported as failed", JournalPreparedIsFailed);
                Run("journal: DONE stays unreported until REPORTED", JournalDoneThenReported);
                Run("journal: a torn last line is skipped", JournalTornLine);
                Run("journal: compaction drops old reported jobs only", JournalCompaction);
                Run("update: version comparison", VersionComparison);
                Run("update: SHA-256 comparison", Sha256Comparison);
                Run("update: unsigned files are refused", UnsignedRefused);
                Run("update: zip entries outside the target are refused", ZipSlipRefused);
                Run("update: signed exe is accepted against itself, a tampered copy is refused", SignedExe);
                Run("update: exe version must equal latestVersion and be newer (no downgrade)", ExpectedVersion);
                Run("update: Microsoft signer subject is matched exactly", MicrosoftSubject);
                Run("update: package with an unexpected file, folder or missing file is refused", PackageFileList);
                Run("update: package with a changed config is refused", PackageConfigChanged);
                Run("update: package with an unsigned DLL is refused", PackageUnsignedDll);
                Run("update: package with a DLL or exe from the wrong signer is refused", PackageWrongSigner);
                Run("update: signed package is accepted, a downgrade or other version is refused", PackageSignedDowngrade);
                Run("mail: recipients must be one plain address each", Recipients);
                Run("registration code rules", RegistrationCodes);
            }
            finally
            {
                try { Directory.Delete(_tmp, true); } catch (IOException) { }
            }
            Console.WriteLine();
            Console.WriteLine(_passed + " passed, " + _failed + " failed");
            return _failed == 0 ? 0 : 1;
        }

        private static void Run(string name, Action test)
        {
            try
            {
                test();
                _passed++;
                Console.WriteLine("PASS  " + name);
            }
            catch (SkipException ex)
            {
                _passed++;
                Console.WriteLine("SKIP  " + name + " (" + ex.Message + ")");
            }
            catch (Exception ex)
            {
                _failed++;
                Console.WriteLine("FAIL  " + name + ": " + ex.Message);
            }
        }

        private sealed class SkipException : Exception
        {
            public SkipException(string m) : base(m) { }
        }

        private static void True(bool cond, string what)
        {
            if (!cond) throw new Exception(what);
        }

        private static void Eq(object expected, object actual, string what)
        {
            if (!Equals(expected, actual)) throw new Exception(what + ": expected <" + expected + "> got <" + actual + ">");
        }

        private static string NewJournalPath() => Path.Combine(_tmp, Guid.NewGuid().ToString("N") + ".jsonl");

        // ───────── journal ─────────

        private static void JournalCallingIsUncertain()
        {
            var path = NewJournalPath();
            var j = new JobJournal(path);
            j.Append("42", JournalState.Prepared, mode: "send", clientMailId: "c-1");
            j.Append("42", JournalState.Calling);

            var reopened = new JobJournal(path);   // as after a crash
            var r = reopened.Get("42");
            Eq(JournalState.Calling, r.State, "state");
            Eq("send", r.Mode, "mode kept from PREPARED");
            Eq("c-1", r.ClientMailId, "clientMailId kept");
            Eq(1, reopened.Unreported().Count, "unreported count");
            Eq("uncertain", JobJournal.OutcomeOf(r).Status, "outcome");
            True(JobJournal.OutcomeOf(r).Error.Contains("送信済み"), "message tells to check Sent Items");
        }

        private static void JournalPreparedIsFailed()
        {
            var j = new JobJournal(NewJournalPath());
            j.Append("7", JournalState.Prepared, mode: "draft", clientMailId: "c-7");
            Eq("failed", JobJournal.OutcomeOf(j.Get("7")).Status, "outcome");

            j.Append("8", JournalState.Prepared, mode: "draft", clientMailId: "c-8");
            j.Append("8", JournalState.Calling);
            Eq("uncertain", JobJournal.OutcomeOf(j.Get("8")).Status, "draft interrupted in Save is uncertain");
        }

        private static void JournalDoneThenReported()
        {
            var path = NewJournalPath();
            var j = new JobJournal(path);
            j.Append("1", JournalState.Prepared, mode: "send", clientMailId: "c");
            j.Append("1", JournalState.Calling);
            j.Append("1", JournalState.Done, status: "sent");
            Eq(1, j.Unreported().Count, "DONE is still to report");
            Eq("sent", JobJournal.OutcomeOf(j.Get("1")).Status, "outcome of DONE");

            j.Append("1", JournalState.Reported);
            var reopened = new JobJournal(path);
            Eq(0, reopened.Unreported().Count, "nothing left to report");
            Eq("sent", reopened.Get("1").Status, "status kept after REPORTED");
            True(reopened.Get("unknown") == null, "unknown id is null");
        }

        private static void JournalTornLine()
        {
            var path = NewJournalPath();
            var j = new JobJournal(path);
            j.Append("5", JournalState.Prepared, mode: "send", clientMailId: "c");
            File.AppendAllText(path, "{\"jobId\":\"5\",\"state\":\"DO", new UTF8Encoding(false));
            var reopened = new JobJournal(path);
            Eq(JournalState.Prepared, reopened.Get("5").State, "torn line ignored");
            reopened.Append("6", JournalState.Prepared, mode: "draft", clientMailId: "d");
            // The new line must start after the torn one, not be glued to it.
            var again = new JobJournal(path);
            Eq(JournalState.Prepared, again.Get("5").State, "old record intact");
            True(again.Get("6") != null, "entry written after a torn line is readable");
        }

        private static void JournalCompaction()
        {
            var path = NewJournalPath();
            var old = DateTime.Now.AddDays(-40).ToString("o");
            File.WriteAllText(path,
                "{\"jobId\":\"old-done\",\"state\":\"PREPARED\",\"mode\":\"send\",\"at\":\"" + old + "\"}\n" +
                "{\"jobId\":\"old-done\",\"state\":\"REPORTED\",\"status\":\"sent\",\"at\":\"" + old + "\"}\n" +
                "{\"jobId\":\"old-open\",\"state\":\"DONE\",\"status\":\"sent\",\"at\":\"" + old + "\"}\n",
                new UTF8Encoding(false));
            var j = new JobJournal(path);
            j.Append("new", JournalState.Done, status: "drafted");
            j.Compact(30);
            var reopened = new JobJournal(path);
            True(reopened.Get("old-done") == null, "old reported job removed");
            True(reopened.Get("old-open") != null, "old unreported job kept");
            True(reopened.Get("new") != null, "recent job kept");
        }

        // ───────── update checks ─────────

        private static void VersionComparison()
        {
            var cur = new Version(1, 0, 0);
            True(UpdateVerifier.IsNewer("1.0.1", cur), "1.0.1 > 1.0.0");
            True(UpdateVerifier.IsNewer("1.1", cur), "1.1 > 1.0.0");
            True(!UpdateVerifier.IsNewer("1.0.0", cur), "same is not newer");
            True(!UpdateVerifier.IsNewer("1.0", new Version(1, 0, 0, 0)), "1.0 == 1.0.0.0");
            True(!UpdateVerifier.IsNewer("0.9.9", cur), "older");
            True(!UpdateVerifier.IsNewer("", cur), "empty");
            True(!UpdateVerifier.IsNewer(null, cur), "null");
            True(!UpdateVerifier.IsNewer("abc", cur), "garbage");
        }

        private static void Sha256Comparison()
        {
            var f = Path.Combine(_tmp, "data.bin");
            File.WriteAllText(f, "abc", new UTF8Encoding(false));
            const string abc = "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad";
            Eq(abc, UpdateVerifier.Sha256Hex(f), "hex");
            True(UpdateVerifier.Sha256Matches(f, abc), "lower case");
            True(UpdateVerifier.Sha256Matches(f, abc.ToUpperInvariant() + "  TeamTask.zip\r\n"), "sha256sum format, upper case");
            True(!UpdateVerifier.Sha256Matches(f, abc.Substring(1) + "0"), "different hash");
            True(!UpdateVerifier.Sha256Matches(f, ""), "empty");
            True(!UpdateVerifier.Sha256Matches(f, "abc"), "short");
        }

        private static void UnsignedRefused()
        {
            var a = Path.Combine(_tmp, "a.exe");
            var b = Path.Combine(_tmp, "b.exe");
            File.WriteAllBytes(a, new byte[] { 0x4D, 0x5A, 1, 2, 3 });
            File.WriteAllBytes(b, new byte[] { 0x4D, 0x5A, 1, 2, 3 });
            True(UpdateVerifier.SignerThumbprint(a) == null, "no signer");
            True(!UpdateVerifier.IsSameSignerAndTrusted(a, b, out var reason), "refused");
            Eq("running exe is not signed", reason, "reason");
        }

        private static void ZipSlipRefused()
        {
            var zip = Path.Combine(_tmp, "evil.zip");
            using (var z = ZipFile.Open(zip, ZipArchiveMode.Create))
            {
                var e = z.CreateEntry("../outside.txt");
                using (var w = new StreamWriter(e.Open())) w.Write("x");
            }
            var target = Path.Combine(_tmp, "extract");
            try
            {
                UpdateVerifier.SafeExtract(zip, target);
                throw new Exception("no exception");
            }
            catch (InvalidDataException) { }
            True(!File.Exists(Path.Combine(_tmp, "outside.txt")), "nothing written outside");

            var good = Path.Combine(_tmp, "good.zip");
            using (var z = ZipFile.Open(good, ZipArchiveMode.Create))
            {
                var e = z.CreateEntry("runtimes/win-x64/native/x.dll");
                using (var w = new StreamWriter(e.Open())) w.Write("x");
            }
            UpdateVerifier.SafeExtract(good, target);
            True(File.Exists(Path.Combine(target, "runtimes", "win-x64", "native", "x.dll")), "nested entry extracted");
        }

        private static void SignedExe()
        {
            var signed = Environment.GetEnvironmentVariable("TEAMTASK_SIGNED_EXE");
            if (string.IsNullOrEmpty(signed) || !File.Exists(signed)) throw new SkipException("TEAMTASK_SIGNED_EXE not set");
            var copy = Path.Combine(_tmp, "copy.exe");
            File.Copy(signed, copy);
            True(UpdateVerifier.SignerThumbprint(signed) != null, "signed exe has a signer");
            True(UpdateVerifier.IsSameSignerAndTrusted(copy, signed, out var reason), "same signer accepted: " + reason);

            var tampered = Path.Combine(_tmp, "tampered.exe");
            var bytes = File.ReadAllBytes(signed);
            bytes[bytes.Length / 3] ^= 0xFF;   // inside the signed image
            File.WriteAllBytes(tampered, bytes);
            True(!UpdateVerifier.IsSameSignerAndTrusted(tampered, signed, out reason), "tampered copy refused");
            Console.WriteLine("      tampered copy reason: " + reason);
        }

        private static void ExpectedVersion()
        {
            var cur = new Version(1, 0, 1);
            True(UpdateVerifier.IsExpectedVersion("1.0.2.0", "1.0.2", cur, out var reason), "same as latest and newer: " + reason);
            True(!UpdateVerifier.IsExpectedVersion("1.0.3.0", "1.0.2", cur, out reason), "exe is not the announced version");
            True(!UpdateVerifier.IsExpectedVersion("1.0.0.0", "1.0.0", cur, out reason), "downgrade refused");
            True(reason.Contains("not newer"), "downgrade reason: " + reason);
            True(!UpdateVerifier.IsExpectedVersion("1.0.1.0", "1.0.1", cur, out reason), "same version refused");
            True(!UpdateVerifier.IsExpectedVersion(null, "1.0.2", cur, out reason), "no file version");
            True(!UpdateVerifier.IsExpectedVersion("1.0.2.0", "x", cur, out reason), "bad latest");
        }

        private static void MicrosoftSubject()
        {
            True(UpdateVerifier.IsMicrosoftSubject("CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, S=Washington, C=US"), "real subject");
            True(!UpdateVerifier.IsMicrosoftSubject("CN=Evil, O=Microsoft Corporation Evil, C=US"), "longer O");
            True(!UpdateVerifier.IsMicrosoftSubject("CN=O=Microsoft Corporation, O=Evil"), "inside another RDN");
            True(!UpdateVerifier.IsMicrosoftSubject("CN=LINEWORKS File Transfer (Internal), O=Contoso, C=JP"), "other O");
            True(!UpdateVerifier.IsMicrosoftSubject(null), "null");
        }

        private static string BinDir => AppDomain.CurrentDomain.BaseDirectory;

        /// <summary>A package folder holding the real config and Microsoft DLLs from the build output, plus <paramref name="exe"/>.</summary>
        private static string NewPackage(string exe)
        {
            var dir = Path.Combine(_tmp, "pkg-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            foreach (var name in UpdateVerifier.PackageFiles)
            {
                if (name == "TeamTask.exe") continue;
                File.Copy(Path.Combine(BinDir, name), Path.Combine(dir, name));
            }
            if (exe != null) File.Copy(exe, Path.Combine(dir, "TeamTask.exe"));
            else File.WriteAllBytes(Path.Combine(dir, "TeamTask.exe"), new byte[] { 0x4D, 0x5A, 1, 2, 3 });
            return dir;
        }

        private static void Refused(string dir, string currentExe, string latest, Version current, string reasonPart)
        {
            True(!UpdateVerifier.VerifyPackage(dir, currentExe, latest, current, out var reason), "refused (" + reasonPart + ")");
            True(reason != null && reason.Contains(reasonPart), "reason <" + reason + "> contains <" + reasonPart + ">");
        }

        private static void PackageFileList()
        {
            var cur = Path.Combine(BinDir, "TeamTask.exe");
            var dir = NewPackage(null);
            File.WriteAllText(Path.Combine(dir, "evil.dll"), "x");
            Refused(dir, cur, "9.0.0", new Version(1, 0, 0), "unexpected file evil.dll");

            dir = NewPackage(null);
            Directory.CreateDirectory(Path.Combine(dir, "runtimes"));
            Refused(dir, cur, "9.0.0", new Version(1, 0, 0), "unexpected folder");

            dir = NewPackage(null);
            File.Delete(Path.Combine(dir, "WebView2Loader.dll"));
            Refused(dir, cur, "9.0.0", new Version(1, 0, 0), "missing WebView2Loader.dll");
        }

        private static void PackageConfigChanged()
        {
            Eq(BuildInfo.ConfigSha256, UpdateVerifier.Sha256Hex(Path.Combine(BinDir, "TeamTask.exe.config")), "built config matches the embedded hash");
            var dir = NewPackage(null);
            File.AppendAllText(Path.Combine(dir, "TeamTask.exe.config"), "<!-- x -->");
            Refused(dir, Path.Combine(BinDir, "TeamTask.exe"), "9.0.0", new Version(1, 0, 0), "TeamTask.exe.config differs");
        }

        private static void PackageUnsignedDll()
        {
            var dir = NewPackage(null);
            File.WriteAllBytes(Path.Combine(dir, "Microsoft.Web.WebView2.WinForms.dll"), new byte[] { 0x4D, 0x5A, 1, 2, 3 });
            Refused(dir, Path.Combine(BinDir, "TeamTask.exe"), "9.0.0", new Version(1, 0, 0), "Microsoft.Web.WebView2.WinForms.dll is not signed");

            // A real Microsoft DLL with one byte changed: the signer is still Microsoft but the signature is broken.
            dir = NewPackage(null);
            var path = Path.Combine(dir, "WebView2Loader.dll");
            var bytes = File.ReadAllBytes(path);
            bytes[bytes.Length / 3] ^= 0xFF;
            File.WriteAllBytes(path, bytes);
            Refused(dir, Path.Combine(BinDir, "TeamTask.exe"), "9.0.0", new Version(1, 0, 0), "WebView2Loader.dll signature is not valid");
        }

        private static void PackageWrongSigner()
        {
            // An exe signed by Microsoft (a WebView2 DLL renamed) is not signed by our certificate.
            var signed = Environment.GetEnvironmentVariable("TEAMTASK_SIGNED_EXE");
            if (string.IsNullOrEmpty(signed) || !File.Exists(signed)) throw new SkipException("TEAMTASK_SIGNED_EXE not set");
            var dir = NewPackage(Path.Combine(BinDir, "Microsoft.Web.WebView2.Core.dll"));
            Refused(dir, signed, "9.0.0", new Version(1, 0, 0), "signer differs");

            // A DLL signed by us (trusted, but not Microsoft) in the place of a Microsoft DLL.
            dir = NewPackage(signed);
            File.Copy(signed, Path.Combine(dir, "Microsoft.Web.WebView2.Core.dll"), true);
            Refused(dir, signed, "9.0.0", new Version(1, 0, 0), "Microsoft.Web.WebView2.Core.dll is not signed by Microsoft");
        }

        private static void PackageSignedDowngrade()
        {
            var signed = Environment.GetEnvironmentVariable("TEAMTASK_SIGNED_EXE");
            if (string.IsNullOrEmpty(signed) || !File.Exists(signed)) throw new SkipException("TEAMTASK_SIGNED_EXE not set");
            var v = Version.Parse(System.Diagnostics.FileVersionInfo.GetVersionInfo(signed).FileVersion);
            var latest = v.Major + "." + v.Minor + "." + v.Build;
            var older = new Version(0, 0, 1);
            var dir = NewPackage(signed);
            True(UpdateVerifier.VerifyPackage(dir, signed, latest, older, out var reason), "valid package accepted: " + reason);
            Refused(dir, signed, latest, new Version(v.Major, v.Minor, v.Build + 1), "not newer");
            Refused(dir, signed, latest, v, "not newer");
            Refused(dir, signed, v.Major + "." + v.Minor + "." + (v.Build + 1), older, "is not");
        }

        private static void Recipients()
        {
            Eq(0, MailJob.FirstBadRecipient(new List<string> { "a@example.com", "b.c+d@sub.example.co.jp" }), "plain addresses");
            Eq(1, MailJob.FirstBadRecipient(new List<string> { "a@example.com; b@example.com" }), "semicolon");
            Eq(2, MailJob.FirstBadRecipient(new List<string> { "a@example.com", "a@example.com,b@example.com" }), "comma");
            Eq(1, MailJob.FirstBadRecipient(new List<string> { "Name <a@example.com>" }), "angle brackets and blank");
            Eq(1, MailJob.FirstBadRecipient(new List<string> { "a @example.com" }), "blank");
            Eq(1, MailJob.FirstBadRecipient(new List<string> { "a@example.com\t" }), "tab");
            Eq(1, MailJob.FirstBadRecipient(new List<string> { "example.com" }), "no @");
            Eq(1, MailJob.FirstBadRecipient(new List<string> { "a@b@example.com" }), "two @");
            Eq(1, MailJob.FirstBadRecipient(new List<string> { "" }), "empty");
            Eq(1, MailJob.FirstBadRecipient(new List<string> { "@example.com" }), "nothing before @");
        }

        private static void RegistrationCodes()
        {
            Eq("ABCD2345", RegistrationCode.Normalize(" abcd-2345 "), "normalize");
            Eq("ABCD2345", RegistrationCode.Normalize("ＡＢＣＤ２３４５"), "full width");
            True(RegistrationCode.IsValid("ABCD2345"), "valid");
            True(!RegistrationCode.IsValid("ABCD234"), "7 chars");
            True(!RegistrationCode.IsValid("ABCD2340"), "0 not allowed");
            True(!RegistrationCode.IsValid("OBCD2345"), "O not allowed");
            True(!RegistrationCode.IsValid("IBCD2345"), "I not allowed");
            True(!RegistrationCode.IsValid("1BCD2345"), "1 not allowed");
        }
    }
}
