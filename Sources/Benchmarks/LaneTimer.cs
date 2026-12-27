using System.Diagnostics;

namespace OfficeIMO.Benchmarks;

/// <summary>Minimum elapsed time and allocation over several rounds, with the lanes of one comparison run in rotating order.</summary>
internal static class LaneTimer {
    internal readonly struct Measurement {
        internal Measurement(double milliseconds, long allocatedBytes) {
            Milliseconds = milliseconds;
            AllocatedBytes = allocatedBytes;
        }

        internal double Milliseconds { get; }
        internal long AllocatedBytes { get; }
    }

    /// <summary>
    /// Runs every action once, or for <paramref name="warmupMilliseconds"/>, to warm it up, then <paramref name="rounds"/> rounds in which each round starts at the next
    /// lane, so no lane always runs first or straight after the same neighbour. Each sample repeats the action
    /// <paramref name="repeat"/> times and reports the time and allocation per call.
    /// </summary>
    internal static Measurement[] Measure(IReadOnlyList<Action> actions, int rounds, int repeat, int warmupMilliseconds = 0) {
        foreach (Action action in actions) {
            var warmup = Stopwatch.StartNew();
            do action(); while (warmup.ElapsedMilliseconds < warmupMilliseconds);
        }
        var results = new Measurement[actions.Count];
        for (int index = 0; index < results.Length; index++) results[index] = new(double.MaxValue, long.MaxValue);
        for (int round = 0; round < rounds; round++) {
            for (int step = 0; step < actions.Count; step++) {
                int index = (round + step) % actions.Count;
                GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
                GC.WaitForPendingFinalizers();
                long before = GetAllocatedBytes();
                var stopwatch = Stopwatch.StartNew();
                for (int call = 0; call < repeat; call++) actions[index]();
                double elapsed = stopwatch.Elapsed.TotalMilliseconds / repeat;
                long allocated = (GetAllocatedBytes() - before) / repeat;
                results[index] = new(Math.Min(results[index].Milliseconds, elapsed), Math.Min(results[index].AllocatedBytes, allocated));
            }
        }
        return results;
    }

    /// <summary>Enough calls per sample that small inputs run for several milliseconds.</summary>
    internal static int RepeatFor(long inputBytes) => (int)Math.Max(1L, Math.Min(64L, 4L * 1024 * 1024 / Math.Max(1L, inputBytes)));

    internal static int RoundsFor(long inputBytes) => inputBytes >= 64L * 1024 * 1024 ? 3 : 7;

#if NETFRAMEWORK
    private static long GetAllocatedBytes() {
        AppDomain.MonitoringIsEnabled = true;
        return AppDomain.CurrentDomain.MonitoringTotalAllocatedMemorySize;
    }
#else
    private static long GetAllocatedBytes() => GC.GetTotalAllocatedBytes(precise: true);
#endif
}
