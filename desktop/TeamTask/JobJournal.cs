using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace TeamTask
{
    /// <summary>States a job goes through on this PC, in order.</summary>
    public static class JournalState
    {
        public const string Prepared = "PREPARED";   // claimed, nothing done in Outlook yet
        public const string Calling = "CALLING";     // Save()/Send() is about to be called
        public const string Done = "DONE";           // Outlook answered; Status holds the result to report
        public const string Reported = "REPORTED";   // the VPS accepted the result (or refused it for good)
    }

    public sealed class JournalRecord
    {
        public string JobId { get; set; }
        public string Mode { get; set; }
        public string ClientMailId { get; set; }
        public string State { get; set; }
        public string Status { get; set; }
        public string Error { get; set; }
        public DateTime At { get; set; }
    }

    /// <summary>
    /// Send journal in %LOCALAPPDATA%\TeamTask\journal.jsonl (one JSON object per line, appended and flushed to disk).
    /// It guarantees that one job id is handled at most once on this PC, and that a result is reported even when the
    /// first report fails or the app stops (same idea as the file-transfer app's journal, 03_DESKTOP_OUTLOOK.md 7).
    /// </summary>
    public sealed class JobJournal
    {
        private readonly string _path;
        private readonly object _gate = new object();
        private readonly Dictionary<string, JournalRecord> _records = new Dictionary<string, JournalRecord>(StringComparer.Ordinal);

        public JobJournal(string path)
        {
            _path = path;
            Load();
        }

        public JournalRecord Get(string jobId)
        {
            lock (_gate) return _records.TryGetValue(jobId, out var r) ? Copy(r) : null;
        }

        /// <summary>Appends one state change and forces it to disk before returning.</summary>
        public void Append(string jobId, string state, string mode = null, string clientMailId = null, string status = null, string error = null)
        {
            var now = DateTime.Now;
            var line = new Dictionary<string, object>
            {
                ["jobId"] = jobId,
                ["state"] = state,
                ["at"] = now.ToString("o", CultureInfo.InvariantCulture),
            };
            if (mode != null) line["mode"] = mode;
            if (clientMailId != null) line["clientMailId"] = clientMailId;
            if (status != null) line["status"] = status;
            if (error != null) line["error"] = error;

            lock (_gate)
            {
                Directory.CreateDirectory(Path.GetDirectoryName(_path));
                var bytes = new UTF8Encoding(false).GetBytes(Json.Serialize(line) + "\n");
                using (var fs = new FileStream(_path, FileMode.Append, FileAccess.Write, FileShare.Read, 4096, FileOptions.WriteThrough))
                {
                    fs.Write(bytes, 0, bytes.Length);
                    fs.Flush(true);
                }
                Apply(line);
            }
        }

        /// <summary>Jobs whose result has not been accepted by the VPS yet (oldest first).</summary>
        public List<JournalRecord> Unreported()
        {
            lock (_gate)
            {
                return _records.Values.Where(r => r.State != JournalState.Reported).OrderBy(r => r.At).Select(Copy).ToList();
            }
        }

        /// <summary>
        /// The result to report for a record. A job that stopped half way is never redone:
        /// stopped before Save/Send = failed (nothing reached Outlook); stopped during Save/Send = uncertain.
        /// </summary>
        public static MailOutcome OutcomeOf(JournalRecord r)
        {
            switch (r.State)
            {
                case JournalState.Prepared:
                    return new MailOutcome { Status = "failed", Error = "アプリが途中で止まったため、メールを作れませんでした。もう一度お試しください" };
                case JournalState.Calling:
                    return new MailOutcome
                    {
                        Status = "uncertain",
                        Error = r.Mode == "send"
                            ? "送信の途中でアプリが止まりました。Outlook の送信済みを確かめてください"
                            : "下書きの保存の途中でアプリが止まりました。Outlook の下書きを確かめてください",
                    };
                default:
                    return new MailOutcome { Status = r.Status ?? "uncertain", Error = r.Error };
            }
        }

        /// <summary>Rewrites the file without reported jobs older than <paramref name="keepDays"/> days.</summary>
        public void Compact(int keepDays = 30)
        {
            lock (_gate)
            {
                if (!File.Exists(_path)) return;
                var limit = DateTime.Now.AddDays(-keepDays);
                var keep = _records.Values.Where(r => r.State != JournalState.Reported || r.At >= limit).OrderBy(r => r.At).ToList();
                if (keep.Count == _records.Count) return;
                var sb = new StringBuilder();
                foreach (var r in keep)
                {
                    var line = new Dictionary<string, object>
                    {
                        ["jobId"] = r.JobId,
                        ["state"] = r.State,
                        ["at"] = r.At.ToString("o", CultureInfo.InvariantCulture),
                    };
                    if (r.Mode != null) line["mode"] = r.Mode;
                    if (r.ClientMailId != null) line["clientMailId"] = r.ClientMailId;
                    if (r.Status != null) line["status"] = r.Status;
                    if (r.Error != null) line["error"] = r.Error;
                    sb.Append(Json.Serialize(line)).Append('\n');
                }
                var tmp = _path + ".tmp";
                File.WriteAllText(tmp, sb.ToString(), new UTF8Encoding(false));
                File.Replace(tmp, _path, null);
                _records.Clear();
                foreach (var r in keep) _records[r.JobId] = r;
            }
        }

        private void Load()
        {
            if (!File.Exists(_path)) return;
            var bytes = File.ReadAllBytes(_path);
            if (bytes.Length > 0 && bytes[bytes.Length - 1] != (byte)'\n')
            {
                // The last write was cut short: end that line so the next entry starts on a line of its own.
                using (var fs = new FileStream(_path, FileMode.Append, FileAccess.Write, FileShare.Read, 16, FileOptions.WriteThrough))
                {
                    fs.WriteByte((byte)'\n');
                    fs.Flush(true);
                }
            }
            foreach (var raw in new UTF8Encoding(false).GetString(bytes).Split('\n'))
            {
                // A line cut short by a power loss is skipped; every earlier line is still valid.
                var o = Json.ParseObject(raw);
                if (o != null) Apply(o);
            }
        }

        private void Apply(Dictionary<string, object> o)
        {
            var id = Json.Str(o, "jobId");
            var state = Json.Str(o, "state");
            if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(state)) return;
            if (!_records.TryGetValue(id, out var r))
            {
                r = new JournalRecord { JobId = id };
                _records[id] = r;
            }
            r.State = state;
            r.Mode = Json.Str(o, "mode") ?? r.Mode;
            r.ClientMailId = Json.Str(o, "clientMailId") ?? r.ClientMailId;
            r.Status = Json.Str(o, "status") ?? r.Status;
            r.Error = Json.Str(o, "error") ?? r.Error;
            if (DateTime.TryParse(Json.Str(o, "at"), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var at)) r.At = at;
        }

        private static JournalRecord Copy(JournalRecord r) => new JournalRecord
        {
            JobId = r.JobId, Mode = r.Mode, ClientMailId = r.ClientMailId, State = r.State, Status = r.Status, Error = r.Error, At = r.At,
        };
    }
}
