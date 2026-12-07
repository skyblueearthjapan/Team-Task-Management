using System;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace TeamTask
{
    internal static class Program
    {
        private const string MutexName = @"Local\TeamTask.SingleInstance";
        private const string ShowEventName = @"Local\TeamTask.ShowWindow";

        public static Icon AppIcon { get; private set; }

        [STAThread]
        private static int Main(string[] args)
        {
            AppPaths.EnsureDataDir();
            using (var mutex = new Mutex(true, MutexName, out var first))
            {
                if (!first)
                {
                    // Already running: ask the first instance to show its window.
                    try
                    {
                        using (var ev = EventWaitHandle.OpenExisting(ShowEventName)) ev.Set();
                    }
                    catch (WaitHandleCannotBeOpenedException) { }
                    return 0;
                }
                try
                {
                    return Run(args);
                }
                finally
                {
                    mutex.ReleaseMutex();
                }
            }
        }

        private static int Run(string[] args)
        {
            Log.Prune();
            Log.Info("Start " + AppPaths.CurrentVersionText + (args.Length > 0 ? " " + string.Join(" ", args) : string.Empty));
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.ThreadException += (s, e) => Log.Error("UI thread exception", e.Exception);
            AppDomain.CurrentDomain.UnhandledException += (s, e) => Log.Error("Unhandled exception", e.ExceptionObject as Exception);

            using (var stream = typeof(Program).Assembly.GetManifestResourceStream("TeamTask.app.ico"))
            {
                AppIcon = stream != null ? new Icon(stream) : SystemIcons.Application;
            }

            var state = AppState.Load();
            var startHidden = args.Any(a => string.Equals(a, "--minimized", StringComparison.OrdinalIgnoreCase));

            using (var api = new ApiClient(AppState.LoadBaseUrl()))
            using (var outlook = new OutlookGateway())
            {
                api.Token = DeviceStore.Load();
                if (string.IsNullOrEmpty(api.Token))
                {
                    using (var reg = new RegistrationForm(api, outlook))
                    {
                        if (reg.ShowDialog() != DialogResult.OK) return 0;
                        SaveRegistration(api, state, reg);
                    }
                    startHidden = false;
                }

                var journal = new JobJournal(AppPaths.JournalFile);
                try { journal.Compact(); }
                catch (Exception ex) { Log.Warn("Journal compaction skipped: " + ex.Message); }

                using (var agent = new MailAgent(api, outlook, journal, new Updater(api), () => state.UserEmail))
                using (var form = new MainForm(api, state, outlook, agent, startHidden))
                using (var showEvent = new EventWaitHandle(false, EventResetMode.AutoReset, ShowEventName))
                {
                    var listener = new Thread(() =>
                    {
                        try
                        {
                            while (showEvent.WaitOne()) form.BeginInvoke(new Action(form.ShowFromTray));
                        }
                        catch (Exception)
                        {
                            // The app is closing (handle or form disposed).
                        }
                    }) { IsBackground = true, Name = "TeamTask show listener" };
                    listener.Start();
                    Application.Run(form);
                }
            }
            Log.Info("Exit");
            return 0;
        }

        public static void SaveRegistration(ApiClient api, AppState state, RegistrationForm reg)
        {
            DeviceStore.Save(reg.Token);
            api.Token = reg.Token;
            state.UserName = reg.UserName;
            state.UserEmail = reg.UserEmail;
            state.Save();
        }
    }
}
