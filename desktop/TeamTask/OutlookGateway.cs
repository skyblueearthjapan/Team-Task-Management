using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading.Tasks;

namespace TeamTask
{
    /// <summary>One mail job claimed from the VPS (spec section 5).</summary>
    public sealed class MailJob
    {
        public string Id { get; set; }
        public string Mode { get; set; }          // "draft" | "send"
        public List<string> To { get; set; } = new List<string>();
        public string Subject { get; set; }
        public string Body { get; set; }
        public string FromEmail { get; set; }

        public static MailJob FromJson(Dictionary<string, object> o)
        {
            if (o == null) return null;
            var job = new MailJob
            {
                Id = Json.Str(o, "id"),
                Mode = Json.Str(o, "mode"),
                To = Json.StrList(o, "to"),
                Subject = Json.Str(o, "subject") ?? string.Empty,
                Body = Json.Str(o, "body") ?? string.Empty,
                FromEmail = Json.Str(o, "fromEmail") ?? string.Empty,
            };
            return string.IsNullOrEmpty(job.Id) ? null : job;
        }
    }

    public sealed class MailOutcome
    {
        public string Status { get; set; }   // drafted | sent | failed | uncertain
        public string Error { get; set; }
    }

    /// <summary>
    /// Classic Outlook through late-bound COM. Every call runs on one STA thread with a time limit, every COM object
    /// is released, and Outlook is never closed by this class.
    /// </summary>
    public sealed class OutlookGateway : IDisposable
    {
        private const int OlMailItem = 0;
        private const int OlFormatPlain = 1;
        private const int OlFolderInbox = 6;
        private const int OlMinimized = 1;
        private const int OlNormalWindow = 2;

        private readonly StaComDispatcher _sta = new StaComDispatcher();
        private static readonly TimeSpan CallTimeout = TimeSpan.FromSeconds(60);

        public static bool IsOutlookRunning()
        {
            var ps = Process.GetProcessesByName("OUTLOOK");
            foreach (var p in ps) p.Dispose();
            return ps.Length > 0;
        }

        public static bool IsOutlookRegistered() => Type.GetTypeFromProgID("Outlook.Application", false) != null;

        /// <summary>SMTP addresses of the Outlook accounts. With startOutlook=false and Outlook closed, returns null.</summary>
        public Task<List<string>> GetAccountsAsync(bool startOutlook)
        {
            if (!startOutlook && !IsOutlookRunning()) return Task.FromResult<List<string>>(null);
            return _sta.InvokeAsync(() =>
            {
                using (var ctx = new ComScope())
                {
                    dynamic ns = ctx.Track(((dynamic)ctx.App()).GetNamespace("MAPI"));
                    dynamic accounts = ctx.Track(ns.Accounts);
                    int count = accounts.Count;
                    var list = new List<string>(count);
                    for (var i = 1; i <= count; i++)
                    {
                        dynamic a = ctx.Track(accounts.Item(i));
                        string smtp = SafeString(() => (string)a.SmtpAddress);
                        if (!string.IsNullOrWhiteSpace(smtp)) list.Add(smtp.Trim());
                    }
                    return list;
                }
            }, CallTimeout);
        }

        /// <summary>
        /// Makes the draft or sends the mail. <paramref name="beforeCommit"/> runs on the STA thread right before
        /// Save()/Send() so the caller can persist CALLING first. Exceptions after that point mean "uncertain" for send.
        /// </summary>
        public async Task<MailOutcome> ProcessAsync(MailJob job, Action beforeCommit)
        {
            var gate = new object();
            var committing = false;
            var abandoned = false;
            try
            {
                return await _sta.InvokeAsync(() =>
                {
                    using (var ctx = new ComScope())
                    {
                        dynamic app = ctx.App();
                        dynamic ns = ctx.Track(app.GetNamespace("MAPI"));
                        dynamic account = FindAccount(ctx, ns, job.FromEmail);
                        if (account == null)
                        {
                            return new MailOutcome { Status = "failed", Error = "Outlook に " + job.FromEmail + " のアカウントがありません" };
                        }
                        dynamic item = ctx.Track(app.CreateItem(OlMailItem));
                        item.SendUsingAccount = account;
                        item.To = string.Join("; ", job.To);
                        item.Subject = job.Subject;
                        item.BodyFormat = OlFormatPlain;
                        item.Body = job.Body;

                        lock (gate)
                        {
                            // After a time-out the caller has already reported; a late thread must not send.
                            if (abandoned) throw new OutlookTimeoutException("abandoned before commit");
                            beforeCommit();
                            committing = true;
                        }
                        if (job.Mode == "send")
                        {
                            item.Send();
                            return new MailOutcome { Status = "sent" };
                        }
                        item.Save();
                        return new MailOutcome { Status = "drafted" };
                    }
                }, CallTimeout).ConfigureAwait(false);
            }
            catch (Exception ex) when (ex is COMException || ex is InvalidComObjectException || ex is OutlookTimeoutException
                                       || ex is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException || ex is InvalidCastException
                                       || ex is ArgumentException || ex is UnauthorizedAccessException)
            {
                bool wasCommitting;
                lock (gate)
                {
                    abandoned = true;
                    wasCommitting = committing;
                }
                Log.Error("Outlook job " + job.Id + " (" + job.Mode + ") failed; committing=" + wasCommitting, ex);
                if (wasCommitting && job.Mode == "send")
                {
                    return new MailOutcome { Status = "uncertain", Error = "送信の途中で Outlook から応答がありませんでした。Outlook の送信済みを確かめてください" };
                }
                return new MailOutcome { Status = "failed", Error = "Outlook でメールを作れませんでした（" + ex.Message + "）" };
            }
        }

        /// <summary>Brings Outlook's main window to the front (starts Outlook when closed).</summary>
        public Task<bool> BringToFrontAsync()
        {
            NativeMethods.AllowSetForegroundWindow(NativeMethods.AsfwAny);
            return _sta.InvokeAsync(() =>
            {
                using (var ctx = new ComScope())
                {
                    dynamic app = ctx.App();
                    dynamic explorer = ctx.Track(app.ActiveExplorer());
                    if (explorer == null)
                    {
                        dynamic ns = ctx.Track(app.GetNamespace("MAPI"));
                        dynamic inbox = ctx.Track(ns.GetDefaultFolder(OlFolderInbox));
                        inbox.Display();
                        return true;
                    }
                    if (SafeInt(() => (int)explorer.WindowState) == OlMinimized) explorer.WindowState = OlNormalWindow;
                    explorer.Activate();
                    return true;
                }
            }, CallTimeout);
        }

        private static dynamic FindAccount(ComScope ctx, dynamic ns, string email)
        {
            if (string.IsNullOrWhiteSpace(email)) return null;
            dynamic accounts = ctx.Track(ns.Accounts);
            int count = accounts.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic a = ctx.Track(accounts.Item(i));
                string smtp = SafeString(() => (string)a.SmtpAddress);
                if (string.Equals(smtp?.Trim(), email.Trim(), StringComparison.OrdinalIgnoreCase)) return a;
            }
            return null;
        }

        private static string SafeString(Func<string> get)
        {
            try { return get() ?? string.Empty; }
            catch (COMException) { return string.Empty; }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return string.Empty; }
        }

        private static int SafeInt(Func<int> get)
        {
            try { return get(); }
            catch (COMException) { return 0; }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return 0; }
        }

        public void Dispose() => _sta.Dispose();

        /// <summary>Tracks the COM objects of one call and releases them in reverse order (Outlook itself is not closed).</summary>
        private sealed class ComScope : IDisposable
        {
            private readonly List<object> _objects = new List<object>();
            private object _app;

            public object App()
            {
                if (_app != null) return _app;
                var type = Type.GetTypeFromProgID("Outlook.Application", false)
                           ?? throw new COMException("Outlook (classic) is not installed.");
                _app = Activator.CreateInstance(type) ?? throw new COMException("Outlook did not start.");
                _objects.Add(_app);
                return _app;
            }

            public dynamic Track(object o)
            {
                if (o != null && Marshal.IsComObject(o)) _objects.Add(o);
                return o;
            }

            public void Dispose()
            {
                for (var i = _objects.Count - 1; i >= 0; i--)
                {
                    try { Marshal.ReleaseComObject(_objects[i]); }
                    catch (Exception) { }
                }
                _objects.Clear();
            }
        }
    }
}
