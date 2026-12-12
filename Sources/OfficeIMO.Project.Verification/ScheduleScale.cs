using System.Diagnostics;
using System.Text.Json;
using OfficeIMO.Project;

internal static class ScheduleScale {
    internal static int Run(int count, string mode) {
        if (count < 1 || count > 100000 || (mode != "dense" && mode != "cancel")) throw new ArgumentException("Use 1–100000 tasks and dense/cancel mode.");
        using var document = ProjectDocument.Create();
        var start = new DateTime(2026, 10, 5, 8, 0, 0); document.Settings.StartDate = start;
        document.Calendar = document.Calendars.AddStandardWorkingWeek();
        var tasks = new List<ProjectTask>();
        for (int i = 0; i < count; i++) {
            var task = document.Tasks.Add("Task " + i); task.Duration = ProjectDuration.WorkingMinutes(1);
            for (int preceding = Math.Max(0, i - 4); preceding < i; preceding++) document.Dependencies.Add(tasks[preceding], task);
            tasks.Add(task);
        }
        long revision = document.Revision;
        using var cancellation = new CancellationTokenSource();
        if (mode == "cancel") cancellation.CancelAfter(10);
        long allocatedBefore = GC.GetAllocatedBytesForCurrentThread();
        var clock = Stopwatch.StartNew();
        ProjectScheduleResult? result = null; bool canceled = false;
        try { result = document.CalculateSchedule(cancellationToken: cancellation.Token); }
        catch (OperationCanceledException) when (mode == "cancel") { canceled = true; }
        clock.Stop();
        long allocated = GC.GetAllocatedBytesForCurrentThread() - allocatedBefore;
        if (mode == "cancel" && (!canceled || clock.ElapsedMilliseconds > 5000)) throw new InvalidDataException("Cancellation did not meet its response budget.");
        if (result != null) {
            result.Report.ThrowIfErrors();
            if (result.Tasks.Count != count) throw new InvalidDataException("Dense schedule lost tasks.");
            // Every task follows the previous minute on an 8–12/13–17 working week.
            // Count the occupied minute so 11:59 finishes at noon and the next task starts at 13:00.
            for (int i = 0; i < count; i++) {
                int days = i / 480, minute = i % 480;
                var expected = start.AddDays(days / 5 * 7 + days % 5).AddMinutes(minute + (minute >= 240 ? 60 : 0));
                var actual = result.Tasks[i];
                if (actual.TaskUid != tasks[i].Uid || actual.Start != expected || actual.Finish != expected.AddMinutes(1) ||
                    !actual.IsCritical || actual.TotalSlackMinutes != 0)
                    throw new InvalidDataException($"Task {tasks[i].Uid} differs from the independent chain expectation at {expected:O}.");
            }
        }
        if (document.Revision != revision || tasks.Any(t => t.Start.HasValue)) throw new InvalidDataException("Calculation changed stored values.");
        Console.WriteLine(JsonSerializer.Serialize(new { tasks = count, mode, canceled, elapsedMs = clock.Elapsed.TotalMilliseconds,
            allocatedBytes = allocated, peakWorkingSetBytes = Process.GetCurrentProcess().PeakWorkingSet64, results = result?.Tasks.Count }));
        return 0;
    }
}
