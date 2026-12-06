using System.Security.Cryptography;
using System.Text.Json;
using System.Xml;
using OfficeIMO.Project;

/// <summary>Qualifies one weekly dependency update against independently exported before and after documents.</summary>
internal static class WeeklyUpdateProof {
    internal static int Run(string input, string producerBefore, string producerAfter, string output) {
        if (Directory.Exists(output)) throw new IOException("Choose a new output directory.");
        using var beforeDocument = ProjectDocument.Load(producerBefore);
        using var afterDocument = ProjectDocument.Load(producerAfter);
        RequireXml(beforeDocument, producerBefore);
        RequireXml(afterDocument, producerAfter);
        var before = ReadCase(beforeDocument);
        var after = ReadCase(afterDocument);
        Equal(before.Predecessor.Uid, after.Predecessor.Uid, "Producer predecessor UID");
        Equal(before.Successor.Uid, after.Successor.Uid, "Producer successor UID");
        Equal(before.Assignment.Uid, after.Assignment.Uid, "Producer work assignment UID");
        if (LagMinutes(before.Link, beforeDocument) == LagMinutes(after.Link, afterDocument) || after.Link.Lag is not ProjectDuration lag
            || before.Successor.Finish == after.Successor.Finish)
            throw new InvalidDataException("Producer fixtures must show a changed working lag and a moved successor milestone.");
        CompareWork(before, after, "Producer work retained by the lag edit");
        EqualRows(WorkCurves(before.Assignment), WorkCurves(after.Assignment), "Producer timephased work retained by the lag edit");

        using var document = ProjectDocument.Load(input);
        if (document.NativeInfo is not { IsTemplate: false, Generation: "MPP14" } nativeInfo)
            throw new InvalidDataException("The weekly update requires an MPP14 project input.");
        byte[] sourceBytes = File.ReadAllBytes(input);
        using (var unchanged = new MemoryStream()) {
            document.Save(unchanged);
            if (!sourceBytes.AsSpan().SequenceEqual(unchanged.GetBuffer().AsSpan(0, checked((int)unchanged.Length))))
                throw new InvalidDataException("The unchanged native save did not retain the input bytes.");
        }

        var source = ReadCase(document);
        CompareStored(beforeDocument, before, document, source, "Native input", verifyTotalSlack: false);
        var nativeWork = WorkCurves(source.Assignment).Where(interval => interval.Type == 1).ToArray();
        if (nativeWork.Length == 0 || nativeWork.Sum(interval => interval.Minutes) != before.Assignment.RemainingWork?.Minutes)
            throw new InvalidDataException("The native remaining-work intervals must account for the producer assignment's work.");
        var originalLag = source.Link.Lag;
        long revision = document.Revision;
        var impact = document.PreviewDependencyLag(source.Link, lag);
        Equal(revision, document.Revision, "Preview left source revision unchanged");
        Equal(originalLag, source.Link.Lag, "Preview left the source dependency unchanged");
        ComparePreview(before, impact.Before, "Before preview");
        ComparePreview(after, impact.After, "After preview");
        document.ApplyDependencyLag(impact);

        Directory.CreateDirectory(output);
        string updated = Path.Combine(output, "updated.mpp");
        var assessment = document.AssessSave(updated);
        assessment.ThrowIfErrors();
        assessment.ThrowIfLoss();
        document.Save(updated);
        if (!sourceBytes.AsSpan().SequenceEqual(File.ReadAllBytes(input)))
            throw new InvalidDataException("The source project changed during the weekly update.");

        using var reopened = ProjectDocument.Load(updated);
        if (reopened.NativeInfo is not { IsTemplate: false } updatedInfo)
            throw new InvalidDataException("The saved weekly update did not reopen as a native project.");
        Equal(nativeInfo.Generation, updatedInfo.Generation, "Saved native generation");
        var reopenedCase = ReadCase(reopened);
        CompareStored(afterDocument, after, reopened, reopenedCase, "Immediate native reopen", verifyTotalSlack: false);
        EqualRows(nativeWork, WorkCurves(reopenedCase.Assignment).Where(interval => interval.Type == 1),
            "Immediate native reopen compact work intervals");
        Console.WriteLine(JsonSerializer.Serialize(new {
            generation = updatedInfo.Generation,
            sourceSha256 = Convert.ToHexString(SHA256.HashData(sourceBytes)).ToLowerInvariant(),
            outputSha256 = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(updated))).ToLowerInvariant(),
            predecessorUid = after.Predecessor.Uid,
            successorUid = after.Successor.Uid,
            beforeFinish = before.Successor.Finish,
            afterFinish = after.Successor.Finish,
            afterFreeSlackMinutes = after.Successor.FreeSlackMinutes,
            afterTotalSlackMinutes = after.Successor.TotalSlackMinutes,
            assignmentUid = after.Assignment.Uid,
            assignmentWorkMinutes = after.Assignment.Work?.Minutes,
            nativeWorkIntervalCount = nativeWork.Length,
            remainingWorkDays = RemainingWorkDays(after.Assignment),
            strictSave = true,
            output = updated
        }));
        return 0;
    }

    /// <summary>Checks an application re-export against the independent producer result after native open and resave.</summary>
    internal static int VerifyReadback(string producerAfter, string applicationReexport) {
        using var expected = ProjectDocument.Load(producerAfter);
        using var observed = ProjectDocument.Load(applicationReexport);
        RequireXml(expected, producerAfter);
        RequireXml(observed, applicationReexport);
        var expectedCase = ReadCase(expected);
        var observedCase = ReadCase(observed);
        CompareStored(expected, expectedCase, observed, observedCase, "Application readback", verifyTotalSlack: true);
        EqualRows(WorkCurves(expectedCase.Assignment), WorkCurves(observedCase.Assignment), "Application readback timephased work");
        Console.WriteLine(JsonSerializer.Serialize(new {
            successorUid = observedCase.Successor.Uid,
            successorFinish = observedCase.Successor.Finish,
            assignmentUid = observedCase.Assignment.Uid,
            remainingWorkDays = RemainingWorkDays(observedCase.Assignment),
            checkedIntervalCount = WorkCurves(observedCase.Assignment).Length
        }));
        return 0;
    }

    private static void ComparePreview(WeeklyCase expected, ProjectDependencyLagSchedule observed, string stage) {
        observed.Report.ThrowIfErrors();
        var task = observed.Tasks.Single(item => item.TaskUid == expected.Successor.Uid);
        Equal(expected.Successor.Start, task.Start, stage + " successor start");
        Equal(expected.Successor.Finish, task.Finish, stage + " successor finish");
        Equal(expected.Successor.EarlyStart, task.EarlyStart, stage + " successor early start");
        Equal(expected.Successor.EarlyFinish, task.EarlyFinish, stage + " successor early finish");
        Equal(expected.Successor.LateStart, task.LateStart, stage + " successor late start");
        Equal(expected.Successor.LateFinish, task.LateFinish, stage + " successor late finish");
        Equal(expected.Successor.FreeSlackMinutes, task.FreeSlackMinutes, stage + " successor free float");
        Equal(expected.Successor.TotalSlackMinutes, task.TotalSlackMinutes, stage + " successor total float");
        Equal(expected.Successor.IsCritical, task.IsCritical, stage + " successor critical flag");

        var assignment = observed.Assignments.Single(item => item.AssignmentUid == expected.Assignment.Uid);
        Equal(expected.Assignment.Work?.Minutes, assignment.Work.Minutes, stage + " assignment work");
        Equal(expected.Assignment.ActualWork?.Minutes ?? 0, assignment.ActualWork.Minutes, stage + " assignment actual work");
        Equal(expected.Assignment.Start, assignment.Start, stage + " assignment start");
        Equal(expected.Assignment.Finish, assignment.Finish, stage + " assignment finish");
        var days = assignment.Intervals.Where(interval => !interval.IsActual && interval.Work.Minutes != 0)
            .GroupBy(interval => interval.Start.Date).OrderBy(group => group.Key)
            .Select(group => new WorkDay(group.Key, group.Sum(interval => interval.Work.Minutes)));
        EqualRows(RemainingWorkDays(expected.Assignment), days, stage + " daily remaining work, including any interior split gaps");
    }

    private static void CompareStored(ProjectDocument expectedDocument, WeeklyCase expected, ProjectDocument observedDocument,
        WeeklyCase observed, string stage, bool verifyTotalSlack) {
        Equal(expected.Predecessor.Uid, observed.Predecessor.Uid, stage + " predecessor UID");
        Equal(expected.Successor.Uid, observed.Successor.Uid, stage + " successor UID");
        Equal(expectedDocument.Settings.FinishDate, observedDocument.Settings.FinishDate, stage + " project finish");
        Equal(LagMinutes(expected.Link, expectedDocument), LagMinutes(observed.Link, observedDocument), stage + " dependency lag");
        Equal(TaskDates(expected.Predecessor, verifyTotalSlack), TaskDates(observed.Predecessor, verifyTotalSlack), stage + " predecessor dates and float");
        Equal(TaskDates(expected.Successor, verifyTotalSlack), TaskDates(observed.Successor, verifyTotalSlack), stage + " successor dates and float");
        var expectedSummary = expectedDocument.AllTasks.Single(task => task.Uid == 0);
        var observedSummary = observedDocument.AllTasks.Single(task => task.Uid == 0);
        Equal((expectedSummary.Finish, expectedSummary.EarlyFinish, expectedSummary.LateFinish),
            (observedSummary.Finish, observedSummary.EarlyFinish, observedSummary.LateFinish), stage + " summary finish caches");
        Equal(DurationMinutes(expectedSummary.Duration, expectedDocument), DurationMinutes(observedSummary.Duration, observedDocument),
            stage + " summary duration");
        Equal(DurationMinutes(expectedSummary.RemainingDuration, expectedDocument), DurationMinutes(observedSummary.RemainingDuration, observedDocument),
            stage + " summary remaining duration");
        Equal((expected.Placeholder.Uid, expected.Placeholder.Start, expected.Placeholder.Finish),
            (observed.Placeholder.Uid, observed.Placeholder.Start, observed.Placeholder.Finish), stage + " milestone placeholder");
        CompareWork(expected, observed, stage);
    }

    private static ScheduledTaskDates TaskDates(ProjectTask task, bool verifyTotalSlack) =>
        new(task.Start, task.Finish, task.EarlyStart, task.EarlyFinish, task.LateStart, task.LateFinish,
            task.FreeSlackMinutes, verifyTotalSlack ? task.TotalSlackMinutes : null, task.IsCritical);

    private static void CompareWork(WeeklyCase expected, WeeklyCase observed, string stage) {
        Equal(expected.Assignment.Uid, observed.Assignment.Uid, stage + " assignment UID");
        Equal(expected.Assignment.Resource?.Uid, observed.Assignment.Resource?.Uid, stage + " assignment resource UID");
        Equal(expected.Assignment.Start, observed.Assignment.Start, stage + " assignment start");
        Equal(expected.Assignment.Finish, observed.Assignment.Finish, stage + " assignment finish");
        Equal(expected.Predecessor.Work?.Minutes, observed.Predecessor.Work?.Minutes, stage + " predecessor work");
        Equal(expected.Assignment.Work?.Minutes, observed.Assignment.Work?.Minutes, stage + " assignment work");
        Equal(expected.Assignment.ActualWork?.Minutes ?? 0, observed.Assignment.ActualWork?.Minutes ?? 0, stage + " assignment actual work");
        Equal(expected.Assignment.RemainingWork?.Minutes, observed.Assignment.RemainingWork?.Minutes, stage + " assignment remaining work");
        Equal(Baseline(expected.Predecessor.Baselines), Baseline(observed.Predecessor.Baselines), stage + " predecessor baseline");
        Equal(Baseline(expected.Assignment.Baselines), Baseline(observed.Assignment.Baselines), stage + " assignment baseline");
    }

    private static BaselineValues Baseline(IEnumerable<ProjectBaseline> baselines) {
        var baseline = baselines.Single(item => item.Number == 0);
        return new(baseline.Start, baseline.Finish, baseline.Work?.Minutes, baseline.Cost);
    }

    private static WeeklyCase ReadCase(ProjectDocument document) {
        var link = document.Dependencies.Single();
        if (link.Predecessor == null || link.CrossProject == true || link.Type != ProjectDependencyType.FinishToStart
            || link.Successor.IsMilestone != true || link.LagPercent.HasValue || link.Lag is { IsElapsed: true })
            throw new InvalidDataException("The weekly proof requires an existing local finish-to-start link to an unassigned milestone with a working lag.");
        if (document.Assignments.Any(assignment => assignment.Task?.Uid == link.Successor.Uid && assignment.Resource != null))
            throw new InvalidDataException("The successor milestone must not have a real resource assignment.");
        var work = document.Assignments.Single(assignment => assignment.Task?.Uid == link.Predecessor.Uid && assignment.Resource != null);
        if (work.Work is not ProjectWork amount || amount.Minutes <= 0)
            throw new InvalidDataException("The predecessor must have a real assignment with nonzero stored work.");
        var placeholder = document.Assignments.Single(assignment => assignment.Task?.Uid == link.Successor.Uid && assignment.Resource == null);
        Equal(0m, placeholder.Work?.Minutes ?? 0, "Milestone placeholder work");
        return new WeeklyCase(link, link.Predecessor, link.Successor, work, placeholder);
    }

    private static decimal LagMinutes(ProjectDependency link, ProjectDocument document) =>
        DurationMinutes(link.Lag, document) ?? 0;

    private static decimal? DurationMinutes(ProjectDuration? value, ProjectDocument document) =>
        value is ProjectDuration duration ? ProjectTimeUnits.Minutes(duration, document.Settings) : null;

    private static WorkInterval[] WorkCurves(ProjectAssignment assignment) =>
        assignment.TimephasedData.Where(value => value.Type is 1 or 2 or 3 or 4)
            .Select(value => new WorkInterval(value.Type!.Value,
                value.Start ?? throw new InvalidDataException("A producer work interval has no start."),
                value.Finish ?? throw new InvalidDataException("A producer work interval has no finish."),
                XmlConvert.ToTimeSpan(value.Value ?? throw new InvalidDataException("A producer work interval has no value.")).Ticks / (decimal)TimeSpan.TicksPerMinute))
            .OrderBy(value => value.Type).ThenBy(value => value.Start).ThenBy(value => value.Finish).ToArray();

    private static WorkDay[] RemainingWorkDays(ProjectAssignment assignment) {
        var days = WorkCurves(assignment).Where(interval => interval.Type == 1 && interval.Minutes != 0)
            .GroupBy(interval => interval.Start.Date).OrderBy(group => group.Key)
            .Select(group => new WorkDay(group.Key, group.Sum(interval => interval.Minutes))).ToArray();
        if (days.Length == 0 || days.Sum(day => day.Minutes) != assignment.RemainingWork?.Minutes)
            throw new InvalidDataException("Producer XML must account for the assignment's remaining work in timephased intervals.");
        return days;
    }

    private static void RequireXml(ProjectDocument document, string path) {
        if (document.SourceSaveVersion == null || document.NativeInfo != null)
            throw new InvalidDataException("Expected Microsoft Project XML evidence: " + path);
    }

    private static void Equal<T>(T expected, T observed, string location) {
        if (!EqualityComparer<T>.Default.Equals(expected, observed))
            throw new InvalidDataException($"{location} differs. Expected {expected}; observed {observed}.");
    }

    private static void EqualRows<T>(IEnumerable<T> expected, IEnumerable<T> observed, string location) {
        if (!expected.SequenceEqual(observed))
            throw new InvalidDataException($"{location} differs. Expected {JsonSerializer.Serialize(expected)}; observed {JsonSerializer.Serialize(observed)}.");
    }

    private sealed record WeeklyCase(ProjectDependency Link, ProjectTask Predecessor, ProjectTask Successor, ProjectAssignment Assignment,
        ProjectAssignment Placeholder);
    private sealed record ScheduledTaskDates(DateTime? Start, DateTime? Finish, DateTime? EarlyStart, DateTime? EarlyFinish,
        DateTime? LateStart, DateTime? LateFinish, decimal? FreeFloat, decimal? TotalFloat, bool? Critical);
    private sealed record BaselineValues(DateTime? Start, DateTime? Finish, decimal? WorkMinutes, decimal? Cost);
    private sealed record WorkInterval(int Type, DateTime Start, DateTime Finish, decimal Minutes);
    private sealed record WorkDay(DateTime Day, decimal Minutes);
}
