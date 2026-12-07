using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TeamTask
{
    /// <summary>Registration code rules (spec 2-1): 8 letters/digits, upper case, without 0 O 1 I.</summary>
    public static class RegistrationCode
    {
        private const string Allowed = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";

        /// <summary>Upper-cases, turns full-width into half-width and drops blanks and dashes.</summary>
        public static string Normalize(string text)
        {
            if (text == null) return string.Empty;
            var sb = new StringBuilder();
            foreach (var raw in text.Normalize(NormalizationForm.FormKC))
            {
                if (char.IsWhiteSpace(raw) || raw == '-' || raw == '‐' || raw == '−' || raw == 'ー') continue;
                sb.Append(char.ToUpperInvariant(raw));
            }
            return sb.ToString();
        }

        public static bool IsValid(string normalized) => normalized != null && normalized.Length == 8 && normalized.All(c => Allowed.IndexOf(c) >= 0);
    }

    /// <summary>First run: the person enters the registration code from the administrator (spec 2-1).</summary>
    public sealed class RegistrationForm : Form
    {
        private readonly ApiClient _api;
        private readonly OutlookGateway _outlook;
        private readonly TextBox _code = new TextBox();
        private readonly Label _accountsLabel = new Label();
        private readonly Label _message = new Label();
        private readonly Button _ok = new Button();
        private readonly Button _cancel = new Button();
        private List<string> _accounts = new List<string>();
        private Task _accountsLoading = Task.CompletedTask;

        public string Token { get; private set; }
        public string UserName { get; private set; }
        public string UserEmail { get; private set; }

        public RegistrationForm(ApiClient api, OutlookGateway outlook)
        {
            _api = api;
            _outlook = outlook;
            var scale = DeviceDpi / 96f;
            int S(int v) => (int)Math.Round(v * scale);

            Text = "タスク管理 — 初回の登録";
            Icon = Program.AppIcon;
            Font = new Font("Yu Gothic UI", 10f);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.None;
            ClientSize = new Size(S(460), S(330));
            BackColor = Color.White;

            var title = new Label
            {
                Text = "この PC を登録します",
                Font = new Font("Yu Gothic UI", 14f, FontStyle.Bold),
                ForeColor = Color.FromArgb(0x15, 0x56, 0xB0),
                Location = new Point(S(24), S(20)),
                AutoSize = true,
            };
            var lead = new Label
            {
                Text = "管理者から届いた登録コード（英数字 8 文字）を入れて、［登録］を押してください。",
                Location = new Point(S(24), S(60)),
                Size = new Size(S(412), S(44)),
            };
            _code.Location = new Point(S(24), S(108));
            _code.Width = S(220);
            _code.Font = new Font("Consolas", 16f);
            _code.CharacterCasing = CharacterCasing.Upper;
            _code.MaxLength = 12;
            _code.TextChanged += (s, e) => _message.Text = string.Empty;

            var accountsTitle = new Label { Text = "この PC の Outlook のアカウント", Location = new Point(S(24), S(160)), AutoSize = true, ForeColor = Color.DimGray };
            _accountsLabel.Location = new Point(S(24), S(184));
            _accountsLabel.Size = new Size(S(412), S(48));
            _accountsLabel.Text = "Outlook を確かめています…";

            _message.Location = new Point(S(24), S(236));
            _message.Size = new Size(S(412), S(40));
            _message.ForeColor = Color.FromArgb(0xC0, 0x20, 0x20);

            _ok.Text = "登録";
            _ok.Size = new Size(S(120), S(36));
            _ok.Location = new Point(S(316), S(280));
            _ok.BackColor = Color.FromArgb(0x15, 0x56, 0xB0);
            _ok.ForeColor = Color.White;
            _ok.FlatStyle = FlatStyle.Flat;
            _ok.Click += async (s, e) => await RegisterAsync();

            _cancel.Text = "やめる";
            _cancel.Size = new Size(S(100), S(36));
            _cancel.Location = new Point(S(204), S(280));
            _cancel.DialogResult = DialogResult.Cancel;

            Controls.AddRange(new Control[] { title, lead, _code, accountsTitle, _accountsLabel, _message, _ok, _cancel });
            AcceptButton = _ok;
            CancelButton = _cancel;
            Shown += (s, e) => _accountsLoading = LoadAccountsAsync();
        }

        private async Task LoadAccountsAsync()
        {
            if (!OutlookGateway.IsOutlookRegistered())
            {
                _accountsLabel.Text = "Outlook（クラシック）が見つかりません。メールの下書き・送信は使えません。";
                return;
            }
            try
            {
                _accounts = await _outlook.GetAccountsAsync(startOutlook: true) ?? new List<string>();
                _accountsLabel.Text = _accounts.Count == 0 ? "アカウントが見つかりません。" : string.Join("\r\n", _accounts);
            }
            catch (Exception ex)
            {
                Log.Warn("Registration: Outlook accounts could not be read: " + ex.GetType().Name);
                _accountsLabel.Text = "Outlook のアカウントを読めませんでした（登録はできます）。";
            }
        }

        private async Task RegisterAsync()
        {
            var code = RegistrationCode.Normalize(_code.Text);
            if (!RegistrationCode.IsValid(code))
            {
                _message.Text = "登録コードは英数字 8 文字です。もう一度確かめてください。";
                return;
            }
            _ok.Enabled = false;
            _message.ForeColor = Color.DimGray;
            _message.Text = "登録しています…";
            try
            {
                // The server compares the accounts with the person's email, so wait until they are read.
                await _accountsLoading;
                var res = await _api.PostAsync("/api/device/register", new Dictionary<string, object>
                {
                    ["code"] = code,
                    ["machineName"] = Environment.MachineName,
                    ["outlookAccounts"] = _accounts,
                    ["appVersion"] = AppPaths.CurrentVersionText,
                }, auth: false);
                _message.ForeColor = Color.FromArgb(0xC0, 0x20, 0x20);
                var token = Json.Str(res.Body, "deviceToken");
                if (res.Ok && !string.IsNullOrEmpty(token))
                {
                    var user = Json.Obj(res.Body, "user");
                    Token = token;
                    UserName = Json.Str(user, "name");
                    UserEmail = Json.Str(user, "email");
                    Log.Info("Registered this PC.");
                    if (Json.Str(res.Body, "warning") == "outlook_account_missing")
                    {
                        MessageBox.Show(this,
                            "登録できました。\r\n\r\nただし、この PC の Outlook に " + UserEmail + " のアカウントがありません。" +
                            "メールの下書き・送信をするには、Outlook にこのアカウントを追加してください。",
                            Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                    DialogResult = DialogResult.OK;
                    Close();
                    return;
                }
                _message.Text = res.Status == 400
                    ? "登録コードが違うか、期限が切れているか、もう使われています。管理者に新しいコードをもらってください。"
                    : "登録できませんでした（" + res.Status + "）。しばらくしてからもう一度お試しください。";
            }
            catch (Exception ex) when (ex is HttpRequestException || ex is TaskCanceledException)
            {
                _message.ForeColor = Color.FromArgb(0xC0, 0x20, 0x20);
                _message.Text = "サーバーにつながりません。ネットワークを確かめて、もう一度お試しください。";
                Log.Warn("Registration: server not reachable: " + ex.Message);
            }
            finally
            {
                _ok.Enabled = true;
            }
        }
    }
}
