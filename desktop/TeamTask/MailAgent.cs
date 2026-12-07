using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;

namespace TeamTask
{
    /// <summary>
    /// Background loop for mail (spec section 5): heartbeat every 60 s, claim every pollSeconds (and at once after
    /// "mail-queued"), make the draft or send in Outlook, report the result. Jobs are handled one at a time.
    /// </summary>
    public sealed class MailAgent : IDisposable
    {
        private static readonly TimeSpan HeartbeatEvery = TimeSpan.FromSeconds(60);

        private readonly ApiClient _api;
        private readonly OutlookGateway _outlook;
        private readonly JobJournal _journal;
        private readonly Updater _updater;
        private readonly Func<string> _registeredEmail;
        private readonly SemaphoreSlim _wake = new SemaphoreSlim(0, 1);
        private CancellationTokenSource _cts;
        private Task _loop;
        private int _pollSeconds = 10;
        private List<string> _lastAccounts = new List<string>();
        private DateTime _lastNetErrorLog;

        /// <summary>An event for the page: (type, extra fields). Raised on a pool thread.</summary>
        public event Action<string, Dictionary<string, object>> HostEvent;
        /// <summary>The VPS answered 401: the token is revoked. Raised on a pool thread; the loop has stopped.</summary>
        public event Action Revoked;
        /// <summary>An update is staged: the app should exit and run the script. Raised on a pool thread; the loop has stopped.</summary>
        public event Action<string> UpdateReady;

        public bool LastOutlookOk { get; private set; }
        public string LastOutlookEmail { get; private set; }

        public MailAgent(ApiClient api, OutlookGateway outlook, JobJournal journal, Updater updater, Func<string> registeredEmail)
        {
            _api = api;
            _outlook = outlook;
            _journal = journal;
            _updater = updater;
            _registeredEmail = registeredEmail;
        }

        public void Start()
        {
            if (_loop != null) return;
            _cts = new CancellationTokenSource();
            var ct = _cts.Token;
            _loop = Task.Run(() => LoopAsync(ct));
        }

        public void Stop()
        {
            _cts?.Cancel();
            try { _loop?.Wait(TimeSpan.FromSeconds(5)); }
            catch (AggregateException) { }
            _loop = null;
        }

        /// <summary>The page queued a mail: claim now instead of waiting for the next poll.</summary>
        public void Wake()
        {
            try { if (_wake.CurrentCount == 0) _wake.Release(); }
            catch (SemaphoreFullException) { }
        }

        private async Task LoopAsync(CancellationToken ct)
        {
            var nextHeartbeat = DateTime.MinValue;
            while (!ct.IsCancellationRequested)
            {
                try
                {
                    if (DateTime.UtcNow >= nextHeartbeat)
                    {
                        nextHeartbeat = DateTime.UtcNow + HeartbeatEvery;
                        var script = await HeartbeatAsync(ct).ConfigureAwait(false);
                        if (script != null)
                        {
                            UpdateReady?.Invoke(script);
                            return;
                        }
                    }
                    await FlushReportsAsync(ct).ConfigureAwait(false);
                    while (!ct.IsCancellationRequested && await ClaimOneAsync(ct).ConfigureAwait(false)) { }
                }
                catch (DeviceRevokedException)
                {
                    Log.Warn("The VPS answered 401: device token revoked.");
                    Revoked?.Invoke();
                    return;
                }
                catch (OperationCanceledException) when (ct.IsCancellationRequested)
                {
                    return;
                }
                catch (Exception ex) when (ex is HttpRequestException || ex is TaskCanceledException || ex is IOException)
                {
                    if (DateTime.UtcNow - _lastNetErrorLog > TimeSpan.FromMinutes(10))
                    {
                        _lastNetErrorLog = DateTime.UtcNow;
                        Log.Warn("VPS not reachable: " + ex.Message);
                    }
                }
                catch (Exception ex)
                {
                    Log.Error("Mail loop error", ex);
                }

                var wait = TimeSpan.FromSeconds(_pollSeconds);
                var untilHeartbeat = nextHeartbeat - DateTime.UtcNow;
                if (untilHeartbeat < wait) wait = untilHeartbeat < TimeSpan.Zero ? TimeSpan.Zero : untilHeartbeat;
                try { await _wake.WaitAsync(wait, ct).ConfigureAwait(false); }
                catch (OperationCanceledException) { return; }
            }
        }

        private async Task<string> HeartbeatAsync(CancellationToken ct)
        {
            List<string> accounts = null;
            try
            {
                accounts = await _outlook.GetAccountsAsync(startOutlook: false).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                Log.Warn("Outlook accounts could not be read: " + ex.GetType().Name);
            }
            if (accounts != null) _lastAccounts = accounts;
            // Outlook closed is still "ok" when classic Outlook is installed: a job starts it.
            var ok = accounts != null ? accounts.Count > 0 : OutlookGateway.IsOutlookRegistered();

            var res = await _api.PostAsync("/api/agent/heartbeat", new Dictionary<string, object>
            {
                ["appVersion"] = AppPaths.CurrentVersionText,
                ["outlookOk"] = ok,
                ["outlookAccounts"] = _lastAccounts,
                ["machineName"] = Environment.MachineName,
            }, ct).ConfigureAwait(false);

            var registered = _registeredEmail();
            var email = _lastAccounts.FirstOrDefault(a => string.Equals(a, registered, StringComparison.OrdinalIgnoreCase)) ?? _lastAccounts.FirstOrDefault();
            LastOutlookOk = ok;
            LastOutlookEmail = email;
            HostEvent?.Invoke("outlook-status", new Dictionary<string, object> { ["ok"] = ok, ["email"] = email });

            if (!res.Ok) return null;
            var poll = Json.Int(res.Body, "pollSeconds");
            if (poll.HasValue) _pollSeconds = Math.Max(3, Math.Min(300, poll.Value));
            return await _updater.PrepareAsync(
                Json.Str(res.Body, "latestVersion"), Json.Str(res.Body, "updateUrl"), Json.Str(res.Body, "updateSha256"), ct).ConfigureAwait(false);
        }

        /// <summary>Claims and handles one job. Returns true when a job was handled (try again at once).</summary>
        private async Task<bool> ClaimOneAsync(CancellationToken ct)
        {
            var res = await _api.PostAsync("/api/agent/claim", new Dictionary<string, object>(), ct).ConfigureAwait(false);
            if (res.Status == 204 || !res.Ok) return false;
            var job = MailJob.FromJson(Json.Obj(res.Body, "job"));
            if (job == null) return false;

            var known = _journal.Get(job.Id);
            if (known != null)
            {
                // Never handle the same id twice: report what this PC already knows.
                Log.Warn("Job " + job.Id + " was claimed again; journal state " + known.State + " is reported instead.");
                if (known.State == JournalState.Prepared || known.State == JournalState.Calling) Finish(known.JobId, JobJournal.OutcomeOf(known));
                await ReportAsync(_journal.Get(job.Id), ct, force: true).ConfigureAwait(false);
                return true;
            }

            var clientMailId = Guid.NewGuid().ToString("D");
            _journal.Append(job.Id, JournalState.Prepared, mode: job.Mode, clientMailId: clientMailId);
            Log.Info("Job " + job.Id + " claimed (" + job.Mode + ", " + job.To.Count + " recipients).");

            MailOutcome outcome;
            if (job.Mode != "draft" && job.Mode != "send")
            {
                outcome = new MailOutcome { Status = "failed", Error = "知らない種類の依頼です（" + job.Mode + "）" };
            }
            else if (job.To.Count == 0)
            {
                outcome = new MailOutcome { Status = "failed", Error = "宛先がありません" };
            }
            else if (MailJob.FirstBadRecipient(job.To) is var bad && bad > 0)
            {
                outcome = new MailOutcome { Status = "failed", Error = "宛先の形が正しくありません（" + bad + " 件目）" };
            }
            else
            {
                // ProcessAsync never throws: it turns every failure into failed (before Save/Send) or uncertain (after).
                outcome = await _outlook.ProcessAsync(job, () => _journal.Append(job.Id, JournalState.Calling)).ConfigureAwait(false);
            }

            Finish(job.Id, outcome);
            await ReportAsync(_journal.Get(job.Id), ct).ConfigureAwait(false);
            return true;
        }

        private void Finish(string jobId, MailOutcome outcome)
        {
            _journal.Append(jobId, JournalState.Done, status: outcome.Status, error: outcome.Error);
            Log.Info("Job " + jobId + " -> " + outcome.Status);
            HostEvent?.Invoke("mail-result", new Dictionary<string, object> { ["id"] = jobId, ["status"] = outcome.Status });
        }

        /// <summary>Reports results the VPS has not accepted yet (after a failed report or a crash).</summary>
        private async Task FlushReportsAsync(CancellationToken ct)
        {
            foreach (var r in _journal.Unreported())
            {
                if (r.State == JournalState.Prepared || r.State == JournalState.Calling)
                {
                    Log.Warn("Job " + r.JobId + " was interrupted in state " + r.State + "; it is not redone.");
                    Finish(r.JobId, JobJournal.OutcomeOf(r));
                }
                await ReportAsync(_journal.Get(r.JobId), ct).ConfigureAwait(false);
            }
        }

        /// <summary>Sends the stored result. <paramref name="force"/>: also when it was reported before (the VPS handed the job out again).</summary>
        private async Task ReportAsync(JournalRecord r, CancellationToken ct, bool force = false, bool retried = false)
        {
            if (r == null || r.Status == null || (!force && r.State != JournalState.Done)) return;
            var res = await _api.PostAsync("/api/agent/jobs/" + Uri.EscapeDataString(r.JobId) + "/result", new Dictionary<string, object>
            {
                ["status"] = r.Status,
                ["error"] = r.Error,
                ["clientMailId"] = r.ClientMailId,
            }, ct).ConfigureAwait(false);

            if (res.Ok)
            {
                _journal.Append(r.JobId, JournalState.Reported);
            }
            else if (res.Status == 409)
            {
                var code = Json.Str(res.Body, "code") ?? Json.Str(res.Body, "error");
                if (code == "lease_expired_accepting" && !retried)
                {
                    // The lease ran out but the VPS still takes a late result from this device: send it once more.
                    Log.Warn("Result of job " + r.JobId + " answered 409 lease_expired_accepting; sent once more.");
                    await ReportAsync(r, ct, force: true, retried: true).ConfigureAwait(false);
                    return;
                }
                if (r.Status == "sent" || r.Status == "drafted")
                {
                    // Outlook did the work but the VPS does not record it: the journal line stays as the proof.
                    Log.Warn("Job " + r.JobId + " was " + r.Status + " in Outlook (clientMailId " + r.ClientMailId
                             + ") but the VPS refused the result (409, " + (code ?? "no code") + "); journal record kept, not retried.");
                }
                else
                {
                    Log.Warn("Result of job " + r.JobId + " refused by the VPS (409, " + (code ?? "no code") + "); not retried.");
                }
                _journal.Append(r.JobId, JournalState.Reported);
            }
            else if (res.Status >= 400 && res.Status < 500 && res.Status != 408 && res.Status != 429)
            {
                // 404, 400 and the like: the VPS will never accept this result; stop retrying.
                Log.Warn("Result of job " + r.JobId + " refused by the VPS (" + res.Status + "); not retried.");
                _journal.Append(r.JobId, JournalState.Reported);
            }
            else
            {
                Log.Warn("Result of job " + r.JobId + " not accepted yet (" + res.Status + "); retried later.");
            }
        }

        public void Dispose()
        {
            Stop();
            _cts?.Dispose();
        }
    }
}
