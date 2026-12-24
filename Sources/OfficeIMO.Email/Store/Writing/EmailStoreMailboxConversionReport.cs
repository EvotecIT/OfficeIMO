namespace OfficeIMO.Email.Store;

/// <summary>Outcome for one source folder of a whole-mailbox conversion.</summary>
public sealed class EmailStoreMailboxConversionFolder {
    internal EmailStoreMailboxConversionFolder(string sourceFolderId, string? parentFolderId,
        string name, string destinationPath, int succeededCount, int failedCount, long bytesWritten,
        IReadOnlyList<EmailStoreDiagnostic> diagnostics) {
        SourceFolderId = new EmailStoreFolderId(sourceFolderId);
        ParentFolderId = parentFolderId == null ? null : new EmailStoreFolderId(parentFolderId);
        Name = name;
        DestinationPath = destinationPath;
        SucceededCount = succeededCount;
        FailedCount = failedCount;
        BytesWritten = bytesWritten;
        Diagnostics = diagnostics;
    }

    /// <summary>Source folder identifier.</summary>
    public EmailStoreFolderId SourceFolderId { get; }

    /// <summary>Source parent folder identifier, or null for a top-level folder.</summary>
    public EmailStoreFolderId? ParentFolderId { get; }

    /// <summary>Source folder display name.</summary>
    public string Name { get; }

    /// <summary>
    /// Absolute destination of this folder after commit: the mbox file for mbox output, the Maildir folder for
    /// Maildir output, the archive followed by the folder's path inside it for Zimbra output.
    /// </summary>
    public string DestinationPath { get; }

    /// <summary>Messages written for this folder.</summary>
    public int SucceededCount { get; }

    /// <summary>Messages of this folder that were not written.</summary>
    public int FailedCount { get; }

    /// <summary>Message bytes written for this folder.</summary>
    public long BytesWritten { get; }

    /// <summary>Read, conversion and publication diagnostics for this folder and its messages.</summary>
    public IReadOnlyList<EmailStoreDiagnostic> Diagnostics { get; }
}

/// <summary>Aggregate result of a staged, whole-mailbox conversion between store formats.</summary>
public sealed class EmailStoreMailboxConversionReport : OfficeConversionReport {
    private readonly IReadOnlyList<OfficeDiagnostic> _fidelityDiagnostics;

    internal EmailStoreMailboxConversionReport(EmailStoreFormat sourceFormat,
        EmailStoreMailboxFormat targetFormat, string destinationPath, bool committed,
        bool wasTruncated, OfficeLossPolicy lossPolicy,
        IReadOnlyList<EmailStoreMailboxConversionFolder> folders,
        IReadOnlyList<EmailStoreDiagnostic> diagnostics) {
        SourceFormat = sourceFormat;
        TargetFormat = targetFormat;
        DestinationPath = destinationPath;
        Committed = committed;
        WasTruncated = wasTruncated;
        LossPolicy = lossPolicy;
        Folders = folders;
        NativeDiagnostics = diagnostics;
        _fidelityDiagnostics = Project(diagnostics, folders, wasTruncated, destinationPath);
    }

    /// <summary>Format of the source store.</summary>
    public EmailStoreFormat SourceFormat { get; }

    /// <summary>Destination layout.</summary>
    public EmailStoreMailboxFormat TargetFormat { get; }

    /// <summary>Absolute destination directory, or the archive file for Zimbra output.</summary>
    public string DestinationPath { get; }

    /// <summary>Whether the staged output was moved to <see cref="DestinationPath"/>.</summary>
    public bool Committed { get; }

    /// <summary>Whether conversion stopped at the configured message bound.</summary>
    public bool WasTruncated { get; }

    /// <summary>Loss policy the conversion ran under.</summary>
    public OfficeLossPolicy LossPolicy { get; }

    /// <summary>Per-folder outcomes in source folder order.</summary>
    public IReadOnlyList<EmailStoreMailboxConversionFolder> Folders { get; }

    /// <summary>Session, staging and commit diagnostics.</summary>
    public IReadOnlyList<EmailStoreDiagnostic> NativeDiagnostics { get; }

    /// <summary>Messages written across all folders.</summary>
    public int SucceededCount => Folders.Sum(static folder => folder.SucceededCount);

    /// <summary>Messages that were not written.</summary>
    public int FailedCount => Folders.Sum(static folder => folder.FailedCount);

    /// <summary>Message bytes written across all folders.</summary>
    public long BytesWritten => Folders.Sum(static folder => folder.BytesWritten);

    /// <summary>Whether the output was not committed or any message or folder failed.</summary>
    public bool HasErrors => !Committed || FailedCount > 0 ||
        NativeDiagnostics.Any(static item => item.Severity == OfficeDiagnosticSeverity.Error) ||
        Folders.Any(static folder => folder.Diagnostics.Any(static item => item.Severity == OfficeDiagnosticSeverity.Error));

    /// <summary>Category-preserving session, message, truncation and publication diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => _fidelityDiagnostics;

    /// <summary>Whether the conversion approximated, omitted, or failed to preserve source content.</summary>
    public override bool HasLoss => _fidelityDiagnostics.Any(static diagnostic =>
        diagnostic.LossKind != OfficeConversionLossKind.None);

    internal static IReadOnlyList<OfficeDiagnostic> Project(IReadOnlyList<EmailStoreDiagnostic> diagnostics,
        IReadOnlyList<EmailStoreMailboxConversionFolder> folders, bool wasTruncated, string destinationPath) {
        int failed = folders.Sum(static folder => folder.FailedCount);
        return EmailStoreFidelityProjection.ProjectExport(
            diagnostics,
            folders.Select(static folder => (IEnumerable<EmailStoreDiagnostic>)folder.Diagnostics),
            wasTruncated,
            "EMAIL_STORE_MAILBOX_CONVERSION_TRUNCATED",
            "The configured message bound stopped conversion before every source message was attempted.",
            failed,
            "EMAIL_STORE_MAILBOX_CONVERSION_ITEMS_OMITTED",
            failed + " source message(s) were not written to the destination mailbox.",
            destinationPath);
    }
}
