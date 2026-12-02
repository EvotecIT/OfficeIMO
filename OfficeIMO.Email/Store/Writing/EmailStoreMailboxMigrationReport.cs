namespace OfficeIMO.Email.Store;

/// <summary>Read-only destination and source-folder checks for a Thunderbird mailbox migration.</summary>
public sealed class EmailStoreMailboxMigrationPlan {
    internal EmailStoreMailboxMigrationPlan(string sourcePath, string destinationDirectory, string checkpointDirectory,
        int folderCount, IReadOnlyList<EmailStoreDiagnostic> diagnostics) {
        SourcePath = sourcePath;
        DestinationDirectory = destinationDirectory;
        CheckpointDirectory = checkpointDirectory;
        FolderCount = folderCount;
        Diagnostics = diagnostics;
    }

    /// <summary>Absolute source store path.</summary>
    public string SourcePath { get; }
    /// <summary>Absolute path of the new mailbox bundle.</summary>
    public string DestinationDirectory { get; }
    /// <summary>Absolute path of the sibling workspace used for durable resume.</summary>
    public string CheckpointDirectory { get; }
    /// <summary>Number of ordinary source folders to preserve, including empty folders.</summary>
    public int FolderCount { get; }
    /// <summary>Whether the source and destination passed the read-only planning checks.</summary>
    public bool CanMigrate => Diagnostics.All(static diagnostic => diagnostic.Severity != EmailStoreDiagnosticSeverity.Error);
    /// <summary>Source catalog and destination diagnostics. Planning does not read or preflight message payloads.</summary>
    public IReadOnlyList<EmailStoreDiagnostic> Diagnostics { get; }
}

/// <summary>Counts at a durable migration checkpoint.</summary>
public sealed class EmailStoreMailboxMigrationProgress {
    internal EmailStoreMailboxMigrationProgress(int inspectedItems, int writtenItems, int skippedItems) {
        InspectedItems = inspectedItems;
        WrittenItems = writtenItems;
        SkippedItems = skippedItems;
    }

    /// <summary>Number of source items examined and recorded durably.</summary>
    public int InspectedItems { get; }
    /// <summary>Number of messages written to the staged mailboxes.</summary>
    public int WrittenItems { get; }
    /// <summary>Number of examined items that produced no message.</summary>
    public int SkippedItems { get; }
}

/// <summary>Reconciliation of reopened Thunderbird mailboxes with the migration manifest.</summary>
public sealed class EmailStoreMailboxMigrationVerification {
    internal EmailStoreMailboxMigrationVerification(int folderCount, int itemCount, int attachmentCount,
        IReadOnlyList<EmailStoreDiagnostic> diagnostics) {
        FolderCount = folderCount;
        ItemCount = itemCount;
        AttachmentCount = attachmentCount;
        Diagnostics = diagnostics;
    }

    /// <summary>Whether all manifest folders, message frames, portable fields, and attachment evidence matched.</summary>
    public bool IsSuccessful => Diagnostics.All(static diagnostic => diagnostic.Severity != EmailStoreDiagnosticSeverity.Error);
    /// <summary>Number of reopened mailbox files, including empty ones.</summary>
    public int FolderCount { get; }
    /// <summary>Number of reopened messages verified.</summary>
    public int ItemCount { get; }
    /// <summary>Number of reopened top-level by-value attachment payloads verified.</summary>
    public int AttachmentCount { get; }
    /// <summary>Missing, changed, or unexpected destination evidence.</summary>
    public IReadOnlyList<EmailStoreDiagnostic> Diagnostics { get; }
}

/// <summary>Result of a resumable Thunderbird mailbox migration.</summary>
public sealed class EmailStoreMailboxMigrationReport {
    internal EmailStoreMailboxMigrationReport(string destinationDirectory, string checkpointDirectory,
        bool isCommitted, bool wasResumed, int inspectedItems, int writtenItems, int skippedItems,
        bool hasLoss, EmailStoreMailboxMigrationVerification? verification, IReadOnlyList<EmailStoreDiagnostic> diagnostics) {
        DestinationDirectory = destinationDirectory;
        CheckpointDirectory = checkpointDirectory;
        IsCommitted = isCommitted;
        WasResumed = wasResumed;
        InspectedItems = inspectedItems;
        WrittenItems = writtenItems;
        SkippedItems = skippedItems;
        HasLoss = hasLoss;
        Verification = verification;
        Diagnostics = diagnostics;
    }

    /// <summary>Absolute path of the mailbox bundle, if published.</summary>
    public string DestinationDirectory { get; }
    /// <summary>Absolute path used for intermediate resumable state.</summary>
    public string CheckpointDirectory { get; }
    /// <summary>Whether a verified bundle was published or an existing publication was verified on resume.</summary>
    public bool IsCommitted { get; }
    /// <summary>Whether the operation continued an existing migration.</summary>
    public bool WasResumed { get; }
    /// <summary>Number of inspected source items.</summary>
    public int InspectedItems { get; }
    /// <summary>Number of written messages, including verified staged messages if publication was blocked.</summary>
    public int WrittenItems { get; }
    /// <summary>Number of inspected items that did not produce a message.</summary>
    public int SkippedItems { get; }
    /// <summary>Whether source coverage or artifact fidelity was reduced.</summary>
    public bool HasLoss { get; }
    /// <summary>Reopen result when verification ran.</summary>
    public EmailStoreMailboxMigrationVerification? Verification { get; }
    /// <summary>Source, conversion, publication, and recovery diagnostics.</summary>
    public IReadOnlyList<EmailStoreDiagnostic> Diagnostics { get; }
}
