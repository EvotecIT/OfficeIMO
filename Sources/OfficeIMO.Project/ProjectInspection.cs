namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    /// <summary>Summarizes the loaded model without scheduling, serializing or activating embedded content.</summary>
    public ProjectInspection Inspect(CancellationToken cancellationToken = default) {
        EnsureNotDisposed();
        cancellationToken.ThrowIfCancellationRequested();
        return new ProjectInspection(this, ResolveFormat(new ProjectSaveOptions()), cancellationToken);
    }
}

/// <summary>Point-in-time inventory of a Project document. Use AssessSave for destination-specific fidelity.</summary>
public sealed class ProjectInspection {
    internal ProjectInspection(ProjectDocument document, ProjectFileFormat format, CancellationToken token) {
        DefaultSaveFormat = format;
        ModelRevision = document.Revision;
        NativeInfo = document.NativeInfo;
        NativeEditSupport = document.NativeSource switch {
            null => null,
            { Info.HasSignatureStorage: true } => ProjectNativeEditSupport.Signed,
            { CanRecalculate: true } => ProjectNativeEditSupport.Rebuild,
            _ => ProjectNativeEditSupport.PreserveSource
        };
        ReadDiagnostics = Array.AsReadOnly(document.ReadDiagnostics.ToArray());
        CalendarCount = document.Calendars.Count;
        DependencyCount = document.Dependencies.Count;
        foreach (var task in document.AllTasks) {
            token.ThrowIfCancellationRequested();
            if (task.Uid == 0 || task.IsNull == true) continue;
            TaskCount++;
            if (task.IsMilestone == true) MilestoneCount++;
            if (task.IsSummary) SummaryCount++;
        }
        foreach (var resource in document.Resources) {
            token.ThrowIfCancellationRequested();
            if (resource.Uid != 0 && resource.IsNull != true) ResourceCount++;
        }
        foreach (var assignment in document.Assignments) {
            token.ThrowIfCancellationRequested();
            if (assignment.Task is { Uid: not 0, IsNull: not true } &&
                assignment.Resource is { Uid: not 0, IsNull: not true }) AssignmentCount++;
        }
    }

    /// <summary>Model revision when inspected.</summary>
    public long ModelRevision { get; }
    /// <summary>Format selected for a stream save without explicit options.</summary>
    public ProjectFileFormat DefaultSaveFormat { get; }
    /// <summary>Tasks including nested tasks, excluding the UID-zero project summary and empty rows.</summary>
    public int TaskCount { get; }
    /// <summary>Tasks marked as milestones.</summary>
    public int MilestoneCount { get; }
    /// <summary>Summary tasks excluding the project summary.</summary>
    public int SummaryCount { get; }
    /// <summary>Resources excluding the unassigned resource and empty rows.</summary>
    public int ResourceCount { get; }
    /// <summary>Assignments linking counted tasks and resources. Placeholder rows are excluded.</summary>
    public int AssignmentCount { get; }
    /// <summary>Dependency records including external links.</summary>
    public int DependencyCount { get; }
    /// <summary>Calendar definitions in the document.</summary>
    public int CalendarCount { get; }
    /// <summary>Retained native inventory, when present. This can differ from the default save format.</summary>
    public ProjectNativeInfo? NativeInfo { get; }
    /// <summary>How edits to the loaded MPP or MPT are saved, or null for XML, MPX and new documents. Use AssessSave to check a particular edit. Documents opened read-only report PreserveSource.</summary>
    public ProjectNativeEditSupport? NativeEditSupport { get; }
    /// <summary>Observations from parsing the input file.</summary>
    public IReadOnlyList<OfficeDiagnostic> ReadDiagnostics { get; }
}

/// <summary>How the native writer handles edits to a loaded MPP or MPT.</summary>
public enum ProjectNativeEditSupport {
    /// <summary>Edits are written into the source file. Records the model does not cover stay unchanged, and edits that would contradict them are reported.</summary>
    PreserveSource,
    /// <summary>The model covers the whole file, so it can be written again from the model.</summary>
    Rebuild,
    /// <summary>The file is signed. Any edit invalidates the signature.</summary>
    Signed
}
