namespace OfficeIMO.Project;

/// <summary>A single typed value change between two revisions of the same project.</summary>
public sealed class ProjectChange {
    internal ProjectChange(string path, object? before, object? after) {
        Path = path;
        Before = before;
        After = after;
    }
    /// <summary>Ordinal model path, using entity UIDs, baseline numbers and custom field IDs.</summary>
    public string Path { get; }
    /// <summary>Original immutable scalar, or null when absent.</summary>
    public object? Before { get; }
    /// <summary>Proposed immutable scalar, or null when absent.</summary>
    public object? After { get; }
    internal string Owner => Path.Substring(0, Path.LastIndexOf('/'));
    internal string Field => Path.Substring(Path.LastIndexOf('/') + 1);
}

/// <summary>Why a proposed change needs manual reconciliation.</summary>
public enum ProjectMergeConflictKind {
    /// <summary>Both revisions changed the same value differently.</summary>
    DivergentValue,
    /// <summary>One revision removed an object changed in the other.</summary>
    DeleteModify,
    /// <summary>A UID or project identity is ambiguous across the revisions.</summary>
    Identity,
    /// <summary>A predecessor cannot be resolved inside this project.</summary>
    ExternalReference,
    /// <summary>Automatic reconciliation is unavailable for this model change.</summary>
    UnsupportedChange
}

/// <summary>All three values at an unresolved merge path.</summary>
public sealed class ProjectMergeConflict {
    internal ProjectMergeConflict(string path, ProjectMergeConflictKind kind, object? ancestor, object? local, object? incoming) {
        Path = path;
        Kind = kind;
        Ancestor = ancestor;
        Local = local;
        Incoming = incoming;
    }
    /// <summary>Model path requiring review.</summary>
    public string Path { get; }
    /// <summary>Reason the change could not be combined.</summary>
    public ProjectMergeConflictKind Kind { get; }
    /// <summary>Value in the common ancestor.</summary>
    public object? Ancestor { get; }
    /// <summary>Value in the receiving document.</summary>
    public object? Local { get; }
    /// <summary>Value in the incoming document.</summary>
    public object? Incoming { get; }
}

/// <summary>Automatic merge stopped without modifying any input.</summary>
public sealed class ProjectMergeConflictException : InvalidOperationException {
    internal ProjectMergeConflictException(IReadOnlyList<ProjectMergeConflict> conflicts)
        : base($"Project merge requires review of {conflicts.Count} conflicts. First conflict at {conflicts[0].Path}.") {
        Conflicts = conflicts;
    }
    /// <summary>Conflicting paths and values in ordinal path order.</summary>
    public IReadOnlyList<ProjectMergeConflict> Conflicts { get; }
}
