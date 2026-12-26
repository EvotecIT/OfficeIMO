namespace OfficeIMO.Email.Store;

/// <summary>What opening a written PST again and comparing it found: counts, and details without message content.</summary>
public sealed class EmailStorePstVerificationReport {
    internal EmailStorePstVerificationReport(int attemptedItems, int matchedItems,
        int mismatchedItems, int failedItems, IReadOnlyList<EmailStorePstVerificationIssue> issues,
        bool issuesTruncated, string? manifestPath, int failedFolderRoles = 0,
        int attemptedFolders = 0, int matchedFolders = 0, int mismatchedFolders = 0, int failedFolders = 0, int unexpectedFolders = 0) {
        AttemptedItems = attemptedItems;
        MatchedItems = matchedItems;
        MismatchedItems = mismatchedItems;
        FailedItems = failedItems;
        FailedFolderRoles = failedFolderRoles;
        Issues = issues;
        IssuesTruncated = issuesTruncated;
        ManifestPath = manifestPath;
        AttemptedFolders = attemptedFolders;
        MatchedFolders = matchedFolders;
        MismatchedFolders = mismatchedFolders;
        FailedFolders = failedFolders;
        UnexpectedFolders = unexpectedFolders;
    }

    /// <summary>Number of folders compared one by one. Only changing an existing PST does that; other PST outputs report 0.</summary>
    public int AttemptedFolders { get; }

    /// <summary>Number of folders with the expected parent, name and type.</summary>
    public int MatchedFolders { get; }

    /// <summary>Number of folders whose parent, name, type or role differs.</summary>
    public int MismatchedFolders { get; }

    /// <summary>Number of expected folders missing from the written PST.</summary>
    public int FailedFolders { get; }

    /// <summary>Number of folders in the written PST that were not expected.</summary>
    public int UnexpectedFolders { get; }

    /// <summary>Number of written items inspected.</summary>
    public int AttemptedItems { get; }

    /// <summary>Number of destination items matching the source semantic projection.</summary>
    public int MatchedItems { get; }

    /// <summary>Number of readable destination items with semantic differences.</summary>
    public int MismatchedItems { get; }

    /// <summary>Number of items that could not be read or compared.</summary>
    public int FailedItems { get; }

    /// <summary>Number of planned native default-folder roles the stage failed to reproduce.</summary>
    public int FailedFolderRoles { get; }

    /// <summary>Bounded mismatch/failure details. Matching items are summarized rather than retained.</summary>
    public IReadOnlyList<EmailStorePstVerificationIssue> Issues { get; }

    /// <summary>True when additional issues existed beyond the configured report limit.</summary>
    public bool IssuesTruncated { get; }

    /// <summary>Committed aggregate manifest path, or null when no manifest was requested.</summary>
    public string? ManifestPath { get; }

    /// <summary>True when every written item, every compared folder and every planned default-folder role matched.</summary>
    public bool IsSuccessful => AttemptedItems == MatchedItems && MismatchedItems == 0 &&
        FailedItems == 0 && FailedFolderRoles == 0 &&
        MismatchedFolders == 0 && FailedFolders == 0 && UnexpectedFolders == 0;

    internal EmailStorePstVerificationReport WithManifestPath(string manifestPath) =>
        new EmailStorePstVerificationReport(AttemptedItems, MatchedItems, MismatchedItems,
            FailedItems, Issues, IssuesTruncated, manifestPath, FailedFolderRoles,
            AttemptedFolders, MatchedFolders, MismatchedFolders, FailedFolders, UnexpectedFolders);
}
