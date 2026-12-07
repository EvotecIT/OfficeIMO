using System.Diagnostics;

namespace OfficeIMO.Archives.Benchmarks.Codecs;

/// <summary>Minimum elapsed time and allocation over several rounds, with the lanes of one comparison run in rotating order.</summary>
internal static class LaneTimer {
    internal sealed record Measurement(double Milliseconds, long AllocatedBytes);

    /// <summary>
    /// Runs every action once to warm it up, then <paramref name="rounds"/> rounds in which each round starts at the next
    /// lane, so no lane always runs first or straight after the same neighbour. Each sample repeats the action
    /// <paramref name="repeat"/> times and reports the time and allocation per call.
    /// </summary>
    internal static Measurement[] Measure(IReadOnlyList<Action> actions, int rounds, int repeat) {
        foreach (Action action in actions) action();
        var results = new Measurement[actions.Count];
        for (int index = 0; index < results.Length; index++) results[index] = new(double.MaxValue, long.MaxValue);
        for (int round = 0; round < rounds; round++) {
            for (int step = 0; step < actions.Count; step++) {
                int index = (round + step) % actions.Count;
                GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
                GC.WaitForPendingFinalizers();
                long before = GC.GetTotalAllocatedBytes(precise: true);
                var stopwatch = Stopwatch.StartNew();
                for (int call = 0; call < repeat; call++) actions[index]();
                double elapsed = stopwatch.Elapsed.TotalMilliseconds / repeat;
                long allocated = (GC.GetTotalAllocatedBytes(precise: true) - before) / repeat;
                results[index] = new(Math.Min(results[index].Milliseconds, elapsed), Math.Min(results[index].AllocatedBytes, allocated));
            }
        }
        return results;
    }

    /// <summary>Enough calls per sample that small inputs run for several milliseconds.</summary>
    internal static int RepeatFor(long inputBytes) => (int)Math.Clamp(4L * 1024 * 1024 / Math.Max(1L, inputBytes), 1L, 64L);

    internal static int RoundsFor(long inputBytes) => inputBytes >= 64L * 1024 * 1024 ? 3 : 7;
}
