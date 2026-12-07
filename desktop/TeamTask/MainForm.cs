using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Net.Http;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace TeamTask
{
    /// <summary>
    /// The window: WebView2 showing the VPS page, the notification-area icon, and the bridge between the page and
    /// the mail agent (spec section 6). Closing the window only hides it; 終了 in the tray menu ends the app.
    /// </summary>
    public sealed class MainForm : Form
    {
        private readonly ApiClient _api;
        private readonly AppState _state;
        private readonly OutlookGateway _outlook;
        private readonly MailAgent _agent;
        private readonly bool _startHidden;
        private readonly WebView2 _web = new WebView2();
        private readonly Panel _errorPanel = new Panel();
        private readonly Label _errorText = new Label();
        private readonly NotifyIcon _tray = new NotifyIcon();
        private readonly Uri _origin;
        private bool _exiting;
        private bool _reregistering;
        private DateTime _lastSessionRetry = DateTime.MinValue;

        public MainForm(ApiClient api, AppState state, OutlookGateway outlook, MailAgent agent, bool startHidden)
        {
            _api = api;
            _state = state;
            _outlook = outlook;
            _agent = agent;
            _startHidden = startHidden;
            _origin = new Uri(api.BaseUrl);

            var scale = DeviceDpi / 96f;
            AutoScaleMode = AutoScaleMode.None;
            Icon = Program.AppIcon;
            Font = new Font("Yu Gothic UI", 10f);
            BackColor = Color.White;
            UpdateTitle(state.UserName);
            MinimumSize = new Size((int)(600 * scale), (int)(640 * scale));
            Size = new Size((int)(664 * scale), (int)(880 * scale));
            StartPosition = FormStartPosition.CenterScreen;
            RestoreBounds_();

            _web.Dock = DockStyle.Fill;
            _web.DefaultBackgroundColor = Color.White;

            _errorPanel.Dock = DockStyle.Fill;
            _errorPanel.Visible = false;
            _errorPanel.BackColor = Color.White;
            _errorText.Location = new Point((int)(32 * scale), (int)(48 * scale));
            _errorText.Size = new Size((int)(520 * scale), (int)(120 * scale));
            _errorText.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Right;
            var retry = new Button
            {
                Text = "再読み込み",
                Location = new Point((int)(32 * scale), (int)(176 * scale)),
                Size = new Size((int)(140 * scale), (int)(36 * scale)),
                BackColor = Color.FromArgb(0x15, 0x56, 0xB0),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
            };
            retry.Click += async (s, e) => await StartSessionAsync();
            _errorPanel.Controls.Add(_errorText);
            _errorPanel.Controls.Add(retry);
            Controls.Add(_web);
            Controls.Add(_errorPanel);

            var menu = new ContextMenuStrip();
            menu.Items.Add("開く", null, (s, e) => ShowFromTray());
            menu.Items.Add("終了", null, (s, e) => ExitApp());
            _tray.Icon = Program.AppIcon;
            _tray.Text = "タスク管理";
            _tray.ContextMenuStrip = menu;
            _tray.Visible = true;
            _tray.DoubleClick += (s, e) => ShowFromTray();

            _agent.HostEvent += (type, fields) => BeginInvokeSafe(() => PostHostEvent(type, fields));
            _agent.Revoked += () => BeginInvokeSafe(() => _ = HandleRevokedAsync());
            _agent.UpdateReady += script => BeginInvokeSafe(() =>
            {
                Updater.LaunchSwap(script, startMinimized: !Visible);
                ExitApp();
            });

            if (_startHidden) Opacity = 0;
        }

        protected override async void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            _agent.Start();
            await InitWebViewAsync();
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (_startHidden)
            {
                Hide();
                Opacity = 1;
            }
        }

        public void ShowFromTray()
        {
            if (!Visible) Show();
            if (WindowState == FormWindowState.Minimized) WindowState = _state.Maximized ? FormWindowState.Maximized : FormWindowState.Normal;
            Activate();
            NativeMethods.SetForegroundWindow(Handle);
        }

        private void UpdateTitle(string name) => Text = string.IsNullOrWhiteSpace(name) ? "タスク管理" : "タスク管理 — " + name;

        // ───────── WebView2 ─────────

        private async Task InitWebViewAsync()
        {
            try
            {
                var env = await CoreWebView2Environment.CreateAsync(null, AppPaths.WebViewDir);
                await _web.EnsureCoreWebView2Async(env);
            }
            catch (Exception ex) when (ex is WebView2RuntimeNotFoundException || ex is System.Runtime.InteropServices.COMException || ex is InvalidOperationException)
            {
                Log.Error("WebView2 could not start", ex);
                ShowError("画面を表示する部品（Microsoft Edge WebView2 ランタイム）を起動できませんでした。\r\n管理者にご連絡ください。");
                return;
            }

            var core = _web.CoreWebView2;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.IsStatusBarEnabled = false;
            core.Settings.AreHostObjectsAllowed = false;
            core.NavigationStarting += OnNavigationStarting;
            core.NewWindowRequested += OnNewWindowRequested;
            core.WebMessageReceived += OnWebMessageReceived;
            core.NavigationCompleted += OnNavigationCompleted;
            await StartSessionAsync();
        }

        private async Task StartSessionAsync()
        {
            if (_web.CoreWebView2 == null) { await InitWebViewAsync(); return; }
            try
            {
                var res = await _api.PostAsync("/api/device/session", new Dictionary<string, object>());
                var url = Json.Str(res.Body, "url");
                if (res.Ok && Uri.TryCreate(url, UriKind.Absolute, out var u) && IsSameOrigin(u))
                {
                    HideError();
                    _web.CoreWebView2.Navigate(u.AbsoluteUri);
                    return;
                }
                Log.Warn("Session start refused: " + res.Status);
                ShowError("画面を開けませんでした（" + res.Status + "）。\r\nしばらくしてから［再読み込み］を押してください。");
            }
            catch (DeviceRevokedException)
            {
                await HandleRevokedAsync();
            }
            catch (Exception ex) when (ex is HttpRequestException || ex is TaskCanceledException)
            {
                Log.Warn("Session start: server not reachable: " + ex.Message);
                ShowError("サーバーにつながりません。\r\nネットワークを確かめて、［再読み込み］を押してください。");
            }
        }

        private bool IsSameOrigin(Uri u) =>
            u != null && u.Scheme == _origin.Scheme && string.Equals(u.Host, _origin.Host, StringComparison.OrdinalIgnoreCase) && u.Port == _origin.Port;

        private bool IsSameOrigin(string url) => Uri.TryCreate(url, UriKind.Absolute, out var u) && IsSameOrigin(u);

        private void OnNavigationStarting(object sender, CoreWebView2NavigationStartingEventArgs e)
        {
            if (IsSameOrigin(e.Uri) || e.Uri == "about:blank") return;
            e.Cancel = true;
            OpenExternal(e.Uri);
        }

        private void OnNewWindowRequested(object sender, CoreWebView2NewWindowRequestedEventArgs e)
        {
            e.Handled = true;
            if (IsSameOrigin(e.Uri)) _web.CoreWebView2.Navigate(e.Uri);
            else OpenExternal(e.Uri);
        }

        private static void OpenExternal(string url)
        {
            if (!Uri.TryCreate(url, UriKind.Absolute, out var u)) return;
            if (u.Scheme != Uri.UriSchemeHttps && u.Scheme != Uri.UriSchemeHttp && u.Scheme != Uri.UriSchemeMailto) return;
            try { Process.Start(new ProcessStartInfo(u.AbsoluteUri) { UseShellExecute = true })?.Dispose(); }
            catch (Exception ex) { Log.Warn("Could not open a link in the browser: " + ex.GetType().Name); }
        }

        private async void OnNavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            if (e.IsSuccess)
            {
                if (e.HttpStatusCode == 401 && DateTime.Now - _lastSessionRetry > TimeSpan.FromMinutes(1))
                {
                    // The page session ended (14 days unused): get a new one with the device token.
                    _lastSessionRetry = DateTime.Now;
                    await StartSessionAsync();
                    return;
                }
                PostHostEvent("outlook-status", new Dictionary<string, object> { ["ok"] = _agent.LastOutlookOk, ["email"] = _agent.LastOutlookEmail });
                return;
            }
            if (e.WebErrorStatus == CoreWebView2WebErrorStatus.OperationCanceled) return;
            Log.Warn("Page load failed: " + e.WebErrorStatus);
            ShowError("画面を読み込めませんでした。\r\nネットワークを確かめて、［再読み込み］を押してください。");
        }

        private void OnWebMessageReceived(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            if (!IsSameOrigin(e.Source)) return;
            var msg = Json.ParseObject(e.WebMessageAsJson);
            if (msg == null)
            {
                try { msg = Json.ParseObject(e.TryGetWebMessageAsString()); }
                catch (ArgumentException) { }
            }
            switch (Json.Str(msg, "type"))
            {
                case "mail-queued":
                    _agent.Wake();
                    break;
                case "open-outlook":
                    _ = BringOutlookAsync();
                    break;
                case "set-title":
                    var t = Json.Str(msg, "title");
                    if (!string.IsNullOrWhiteSpace(t)) Text = t.Length > 120 ? t.Substring(0, 120) : t;
                    break;
            }
        }

        private async Task BringOutlookAsync()
        {
            try { await _outlook.BringToFrontAsync(); }
            catch (Exception ex) { Log.Warn("Outlook could not be brought to the front: " + ex.GetType().Name); }
        }

        /// <summary>P → page: window.dispatchEvent(new CustomEvent("tt-host", {detail})).</summary>
        private void PostHostEvent(string type, Dictionary<string, object> fields)
        {
            var core = _web.CoreWebView2;
            if (core == null || !IsSameOrigin(core.Source)) return;
            var detail = new Dictionary<string, object>(fields ?? new Dictionary<string, object>()) { ["type"] = type };
            _ = core.ExecuteScriptAsync("window.dispatchEvent(new CustomEvent(\"tt-host\",{detail:" + Json.Serialize(detail) + "}));");
        }

        private void ShowError(string text)
        {
            _errorText.Text = text;
            _errorPanel.Visible = true;
            _errorPanel.BringToFront();
        }

        private void HideError() => _errorPanel.Visible = false;

        // ───────── registration again (401) ─────────

        private async Task HandleRevokedAsync()
        {
            if (_reregistering) return;
            _reregistering = true;
            try
            {
                await Task.Run(() => _agent.Stop());
                DeviceStore.Delete();
                _api.Token = null;
                ShowFromTray();
                MessageBox.Show(this, "この PC の登録が取り消されました。管理者から新しい登録コードをもらって、もう一度登録してください。",
                    "タスク管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
                using (var reg = new RegistrationForm(_api, _outlook))
                {
                    if (reg.ShowDialog(this) != DialogResult.OK)
                    {
                        ExitApp();
                        return;
                    }
                    Program.SaveRegistration(_api, _state, reg);
                    UpdateTitle(_state.UserName);
                }
                _agent.Start();
                await StartSessionAsync();
            }
            finally
            {
                _reregistering = false;
            }
        }

        // ───────── window place, tray, exit ─────────

        private void RestoreBounds_()
        {
            var b = _state.Bounds;
            if (b == null) return;
            var rect = new Rectangle(b[0], b[1], Math.Max(b[2], MinimumSize.Width), Math.Max(b[3], MinimumSize.Height));
            foreach (var screen in Screen.AllScreens)
            {
                if (screen.WorkingArea.IntersectsWith(new Rectangle(rect.X, rect.Y, 200, 50)))
                {
                    StartPosition = FormStartPosition.Manual;
                    Bounds = rect;
                    if (_state.Maximized) WindowState = FormWindowState.Maximized;
                    return;
                }
            }
        }

        private void RememberBounds()
        {
            if (WindowState == FormWindowState.Minimized || !Visible) return;
            var r = WindowState == FormWindowState.Normal ? Bounds : RestoreBounds;
            _state.Bounds = new[] { r.X, r.Y, r.Width, r.Height };
            _state.Maximized = WindowState == FormWindowState.Maximized;
            _state.Save();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            RememberBounds();
            if (!_exiting && e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
                if (!_state.TrayNoticeShown)
                {
                    _state.TrayNoticeShown = true;
                    _state.Save();
                    _tray.ShowBalloonTip(5000, "タスク管理", "画面を閉じても、メールの下書き・送信のために通知領域で動いています。", ToolTipIcon.Info);
                }
                return;
            }
            base.OnFormClosing(e);
        }

        public void ExitApp()
        {
            if (_exiting) return;
            _exiting = true;
            RememberBounds();
            _agent.Stop();
            _tray.Visible = false;
            _tray.Dispose();
            Close();
            Application.ExitThread();
        }

        private void BeginInvokeSafe(Action action)
        {
            if (IsDisposed || !IsHandleCreated) return;
            try { BeginInvoke(action); }
            catch (InvalidOperationException) { }
        }
    }
}
