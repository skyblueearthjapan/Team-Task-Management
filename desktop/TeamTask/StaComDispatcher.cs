using System;
using System.Collections.Concurrent;
using System.Threading;
using System.Threading.Tasks;

namespace TeamTask
{
    /// <summary>Outlook did not answer in time. The stuck STA thread is abandoned; the next call starts a fresh one.</summary>
    public sealed class OutlookTimeoutException : Exception
    {
        public OutlookTimeoutException(string message) : base(message) { }
    }

    /// <summary>
    /// Runs work items one at a time on a dedicated STA thread (same idea as the file-transfer app's Lwft.Outlook).
    /// COM objects are created, used and released inside one work item and never leave this thread.
    /// The thread waits with BlockingCollection, which pumps COM messages while blocked on an STA thread.
    /// </summary>
    public sealed class StaComDispatcher : IDisposable
    {
        private readonly object _gate = new object();
        private Worker _worker;
        private bool _disposed;

        public Task<T> InvokeAsync<T>(Func<T> work, TimeSpan timeout)
        {
            Worker worker;
            lock (_gate)
            {
                if (_disposed) throw new ObjectDisposedException(nameof(StaComDispatcher));
                if (_worker == null || _worker.Abandoned) _worker = new Worker();
                worker = _worker;
            }
            return worker.RunAsync(work, timeout, () =>
            {
                lock (_gate)
                {
                    worker.Abandoned = true;
                    if (ReferenceEquals(_worker, worker)) _worker = null;
                }
            });
        }

        public void Dispose()
        {
            lock (_gate)
            {
                _disposed = true;
                _worker?.Stop();
                _worker = null;
            }
        }

        private sealed class Worker
        {
            private readonly BlockingCollection<Action> _queue = new BlockingCollection<Action>();
            public volatile bool Abandoned;

            public Worker()
            {
                var thread = new Thread(Loop) { IsBackground = true, Name = "TeamTask Outlook STA" };
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
            }

            public async Task<T> RunAsync<T>(Func<T> work, TimeSpan timeout, Action onTimeout)
            {
                var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
                _queue.Add(() =>
                {
                    try { tcs.TrySetResult(work()); }
                    catch (Exception ex) { tcs.TrySetException(ex); }
                });
                var done = await Task.WhenAny(tcs.Task, Task.Delay(timeout)).ConfigureAwait(false);
                if (done != tcs.Task)
                {
                    onTimeout();
                    _queue.CompleteAdding();
                    throw new OutlookTimeoutException("Outlook did not respond within " + (int)timeout.TotalSeconds + " seconds.");
                }
                return await tcs.Task.ConfigureAwait(false);
            }

            public void Stop() => _queue.CompleteAdding();

            private void Loop()
            {
                foreach (var action in _queue.GetConsumingEnumerable()) action();
            }
        }
    }
}
