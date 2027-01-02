namespace OfficeIMO;

/// <summary>Why two people's changes to one document could not be combined.</summary>
public enum OfficeMergeConflictKind {
    /// <summary>Both versions changed the same content differently.</summary>
    BothChanged,
    /// <summary>One version removed content that the other changed.</summary>
    DeletedAndChanged,
    /// <summary>The change can't be combined automatically, such as moved rows beside other edits.</summary>
    Unsupported
}

/// <summary>A place in a document where two sets of changes need a decision.</summary>
public sealed class OfficeMergeConflict {
    internal OfficeMergeConflict(string location, OfficeMergeConflictKind kind, string? ancestor, string? local, string? incoming) {
        Location = location;
        Kind = kind;
        Ancestor = ancestor;
        Local = local;
        Incoming = incoming;
    }

    /// <summary>Where the conflict is, for example <c>Sheet1!B4</c>, <c>paragraph 12</c> or <c>slide 3, shape "Title 1"</c>.</summary>
    public string Location { get; }
    /// <summary>Why the changes could not be combined.</summary>
    public OfficeMergeConflictKind Kind { get; }
    /// <summary>The text in the version both started from, or null when it had none.</summary>
    public string? Ancestor { get; }
    /// <summary>The text in the document the merge was called on, or null when it has none.</summary>
    public string? Local { get; }
    /// <summary>The text in the incoming version, or null when it has none.</summary>
    public string? Incoming { get; }
}

/// <summary>Thrown when changes can't be combined without a decision. None of the documents is modified.</summary>
public sealed class OfficeMergeConflictException : InvalidOperationException {
    internal OfficeMergeConflictException(IReadOnlyList<OfficeMergeConflict> conflicts)
        : base($"The changes could not be combined: {conflicts.Count} {(conflicts.Count == 1 ? "conflict needs" : "conflicts need")} a decision. The first is at {conflicts[0].Location}.") {
        Conflicts = conflicts;
    }

    /// <summary>Every conflict found, in document order.</summary>
    public IReadOnlyList<OfficeMergeConflict> Conflicts { get; }
}
