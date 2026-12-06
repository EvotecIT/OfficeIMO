using System.Diagnostics;

namespace OfficeIMO.Internal {
    internal static partial class OfficeRuntimeCompatibility {
        /// <summary>Completes when the process exits; older frameworks observe the Exited event.</summary>
        internal static async Task WaitForExitAsync(Process process, CancellationToken token) {
#if NET8_0_OR_GREATER
            await process.WaitForExitAsync(token).ConfigureAwait(false);
#else
            token.ThrowIfCancellationRequested();
            var exited = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            EventHandler handler = (_, _) => exited.TrySetResult(true);
            process.EnableRaisingEvents = true;
            process.Exited += handler;
            try {
                if (process.HasExited) exited.TrySetResult(true);
                using (token.Register(() => exited.TrySetCanceled(token))) await exited.Task.ConfigureAwait(false);
                // Exited can fire before redirected output is drained; the parameterless wait covers that.
                process.WaitForExit();
            } finally {
                process.Exited -= handler;
            }
#endif
        }

        /// <summary>Kills the process and, where the framework supports it, its descendants.</summary>
        internal static void KillProcessTree(Process process) {
#if NET8_0_OR_GREATER
            process.Kill(entireProcessTree: true);
#else
            process.Kill();
#endif
        }

        /// <summary>Waits for a task up to a timeout and throws <see cref="TimeoutException"/> when it is exceeded.</summary>
        internal static async Task WaitAsync(Task task, TimeSpan timeout) {
#if NET8_0_OR_GREATER
            await task.WaitAsync(timeout).ConfigureAwait(false);
#else
            using (var delay = new CancellationTokenSource()) {
                if (await Task.WhenAny(task, Task.Delay(timeout, delay.Token)).ConfigureAwait(false) != task) throw new TimeoutException();
                delay.Cancel();
                await task.ConfigureAwait(false);
            }
#endif
        }

        /// <summary>Reads characters with cancellation on every framework.</summary>
        internal static async Task<int> ReadAsync(TextReader reader, char[] buffer, CancellationToken token) {
#if NET8_0_OR_GREATER
            return await reader.ReadAsync(buffer.AsMemory(), token).ConfigureAwait(false);
#else
            token.ThrowIfCancellationRequested();
            int count = await WaitAsync(reader.ReadAsync(buffer, 0, buffer.Length), token).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
            return count;
#endif
        }

        /// <summary>
        /// Waits for a task until it completes or the token is cancelled. Older frameworks ignore the token once a pipe
        /// read is pending, so cancellation ends the wait here; the caller then closes the source, which ends the read.
        /// </summary>
        internal static async Task<T> WaitAsync<T>(Task<T> task, CancellationToken token) {
#if NET8_0_OR_GREATER
            return await task.WaitAsync(token).ConfigureAwait(false);
#else
            if (!token.CanBeCanceled || task.IsCompleted) return await task.ConfigureAwait(false);
            var cancelled = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            using (token.Register(() => cancelled.TrySetResult(true))) {
                if (await Task.WhenAny(task, cancelled.Task).ConfigureAwait(false) != task) {
                    // The abandoned read fails once the source closes; observe it so it is not reported as unobserved.
                    _ = task.ContinueWith(static t => _ = t.Exception, CancellationToken.None, TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);
                    throw new OperationCanceledException(token);
                }
            }
            return await task.ConfigureAwait(false);
#endif
        }

        /// <summary>
        /// Disposes <paramref name="resource"/> when the token is cancelled, which ends reads that older frameworks
        /// leave pending despite the token. The callback runs on whichever thread cancels, often a timer thread, so an
        /// exception from Dispose is contained there; the pending read still fails and reports the cancellation.
        /// </summary>
        internal static CancellationTokenRegistration DisposeOnCancel(CancellationToken token, IDisposable resource) =>
            token.Register(static state => {
                try { ((IDisposable)state!).Dispose(); } catch (Exception) {
                    // Nothing on the cancelling thread can handle it.
                }
            }, resource);
    }
}
