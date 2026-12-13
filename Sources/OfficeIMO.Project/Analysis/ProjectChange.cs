namespace OfficeIMO.Project;

/// <summary>The part of a project a change belongs to.</summary>
public enum ProjectChangeTarget {
    /// <summary>Document properties such as the title and author.</summary>
    Project,
    /// <summary>Project settings such as dates, calendar and working time.</summary>
    Settings,
    /// <summary>A task.</summary>
    Task,
    /// <summary>A resource.</summary>
    Resource,
    /// <summary>An assignment.</summary>
    Assignment,
    /// <summary>A calendar.</summary>
    Calendar,
    /// <summary>A link between two tasks.</summary>
    Dependency,
    /// <summary>A custom-field definition.</summary>
    CustomField,
    /// <summary>A lookup table.</summary>
    LookupTable
}

/// <summary>Splits a model path such as /Task[UID=4]/Baseline[Number=0]/Cost.</summary>
internal readonly struct ProjectChangeAddress {
    internal ProjectChangeAddress(string path) {
        int bracket = path.IndexOf('['), slash = path.IndexOf('/', 1);
        bool keyed = bracket >= 0 && (slash < 0 || bracket < slash);
        int end = keyed ? path.IndexOf(']') + 1 : slash < 0 ? path.Length : slash;
        Target = path.Substring(1, (keyed ? bracket : end) - 1) switch {
            "Settings" => ProjectChangeTarget.Settings,
            "Task" => ProjectChangeTarget.Task,
            "Resource" => ProjectChangeTarget.Resource,
            "Assignment" => ProjectChangeTarget.Assignment,
            "Calendar" => ProjectChangeTarget.Calendar,
            "Dependency" => ProjectChangeTarget.Dependency,
            "Definition" => ProjectChangeTarget.CustomField,
            "LookupTable" => ProjectChangeTarget.LookupTable,
            _ => ProjectChangeTarget.Project
        };
        Uid = keyed && string.CompareOrdinal(path, bracket, "[UID=", 0, 5) == 0 &&
            int.TryParse(path.Substring(bracket + 5, end - bracket - 6), System.Globalization.NumberStyles.AllowLeadingSign,
                System.Globalization.CultureInfo.InvariantCulture, out int uid) ? uid : null;
        PropertyName = end < path.Length ? path.Substring(end + 1) : "";
    }
    internal ProjectChangeTarget Target { get; }
    internal int? Uid { get; }
    internal string PropertyName { get; }
}

/// <summary>One value that differs between two revisions of a project.</summary>
public sealed class ProjectChange {
    internal ProjectChange(string path, object? before, object? after) {
        var address = new ProjectChangeAddress(path);
        Target = address.Target;
        EntityUid = address.Uid;
        PropertyName = address.PropertyName;
        Path = path;
        Before = before;
        After = after;
    }
    /// <summary>What the value belongs to.</summary>
    public ProjectChangeTarget Target { get; }
    /// <summary>UID of the changed task, resource, assignment or calendar; otherwise null.</summary>
    public int? EntityUid { get; }
    /// <summary>The changed property, for example Name or Baseline[Number=0]/Cost. "Exists" marks an added or removed object.</summary>
    public string PropertyName { get; }
    /// <summary>Full model path, using entity UIDs, baseline numbers and custom field IDs.</summary>
    public string Path { get; }
    /// <summary>Value in the first revision, or null when it had none.</summary>
    public object? Before { get; }
    /// <summary>Value in the second revision, or null when it has none.</summary>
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
        var address = new ProjectChangeAddress(path);
        Target = address.Target;
        EntityUid = address.Uid;
        PropertyName = address.PropertyName;
        Path = path;
        Kind = kind;
        Ancestor = ancestor;
        Local = local;
        Incoming = incoming;
    }
    /// <summary>What the conflicting value belongs to.</summary>
    public ProjectChangeTarget Target { get; }
    /// <summary>UID of the affected task, resource, assignment or calendar; otherwise null.</summary>
    public int? EntityUid { get; }
    /// <summary>The conflicting property, for example Name or Baseline[Number=0]/Cost.</summary>
    public string PropertyName { get; }
    /// <summary>Full model path of the conflict.</summary>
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
