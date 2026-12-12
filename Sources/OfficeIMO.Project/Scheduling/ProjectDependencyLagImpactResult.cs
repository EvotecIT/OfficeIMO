using System.Collections.ObjectModel;

namespace OfficeIMO.Project;

/// <summary>The forward finish-to-start restriction used in one calculated schedule.</summary>
public readonly struct ProjectDependencyLagRestriction {
    internal ProjectDependencyLagRestriction(DateTime predecessorFinish, decimal workingLagMinutes, DateTime earliestSuccessorStart) {
        PredecessorFinish = predecessorFinish;
        WorkingLagMinutes = workingLagMinutes;
        EarliestSuccessorStart = earliestSuccessorStart;
    }

    /// <summary>The predecessor finish used by the forward pass.</summary>
    public DateTime PredecessorFinish { get; }
    /// <summary>The relationship lag in working minutes.</summary>
    public decimal WorkingLagMinutes { get; }
    /// <summary>The successor's calculated earliest bound after applying lag on its effective calendar.</summary>
    public DateTime EarliestSuccessorStart { get; }
}

/// <summary>A read-only before-and-after preview for one qualified native milestone lag edit.</summary>
public sealed class ProjectDependencyLagImpactResult {
    internal ProjectDependencyLagImpactResult(ProjectDocument document, ProjectNativeSource source, ProjectDependency dependency,
        ProjectDuration originalLag, ProjectDuration proposedLag, ProjectScheduleResult before, ProjectScheduleResult after,
        ProjectDependencyLagRestriction beforeRestriction, ProjectDependencyLagRestriction afterRestriction) {
        Document = document;
        Source = source;
        Dependency = dependency;
        OriginalLag = originalLag;
        ProposedLag = proposedLag;
        ModelRevision = before.ModelRevision;
        Before = new ProjectScheduleSnapshot(before);
        After = new ProjectScheduleSnapshot(after);
        BeforeRestriction = beforeRestriction;
        AfterRestriction = afterRestriction;
        PredecessorTaskUid = dependency.Predecessor!.Uid;
        SuccessorTaskUid = dependency.Successor.Uid;
    }

    internal ProjectDocument Document { get; }
    internal ProjectNativeSource Source { get; }
    internal ProjectDependency Dependency { get; }

    /// <summary>The originating document's revision. Apply requires this revision.</summary>
    public long ModelRevision { get; }
    /// <summary>The local predecessor's stable task UID.</summary>
    public int PredecessorTaskUid { get; }
    /// <summary>The unassigned terminal milestone's stable task UID.</summary>
    public int SuccessorTaskUid { get; }
    /// <summary>The stored working lag before the edit.</summary>
    public ProjectDuration OriginalLag { get; }
    /// <summary>The requested working lag.</summary>
    public ProjectDuration ProposedLag { get; }
    /// <summary>The calculated schedule for the original document.</summary>
    public ProjectScheduleSnapshot Before { get; }
    /// <summary>The calculated preview for an isolated candidate. Apply the impact to commit the edit.</summary>
    public ProjectScheduleSnapshot After { get; }
    /// <summary>The link restriction that controls the original milestone date.</summary>
    public ProjectDependencyLagRestriction BeforeRestriction { get; }
    /// <summary>The link restriction that controls the proposed milestone date.</summary>
    public ProjectDependencyLagRestriction AfterRestriction { get; }
}

/// <summary>Revision-bound field changes prepared by the qualified native milestone apply operation.</summary>
internal sealed class ProjectNativeLagUpdate {
    internal ProjectNativeLagUpdate(ProjectNativeSource source, long revision, ProjectDependency dependency,
        Dictionary<string, object?> expectedValues) {
        Source = source;
        Revision = revision;
        Dependency = dependency;
        ExpectedValues = new ReadOnlyDictionary<string, object?>(expectedValues);
    }

    internal ProjectNativeSource Source { get; }
    internal long Revision { get; }
    internal ProjectDependency Dependency { get; }
    internal IReadOnlyDictionary<string, object?> ExpectedValues { get; }
}
