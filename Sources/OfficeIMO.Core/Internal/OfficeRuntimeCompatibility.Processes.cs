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
            int count = await reader.ReadAsync(buffer, 0, buffer.Length).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
            return count;
#endif
        }
    }
}
