namespace OfficeIMO.Email.Store;

internal interface IEmailStoreSessionBackend : IDisposable {
    EmailStoreFormat Format { get; }
    string? DisplayName { get; }
    long SourceLength { get; }
    IReadOnlyList<EmailStoreFolderInfo> Folders { get; }
    IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
    IEnumerable<EmailStoreItemReference> EnumerateItems(
        EmailStoreEnumerationOptions options, CancellationToken cancellationToken);
    EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference, CancellationToken cancellationToken);
    EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken);
}

/// <summary>A backend whose source holds messages as they were sent or received.</summary>
internal interface IEmailStoreOriginalMessageBackend : IEmailStoreSessionBackend {
    /// <summary>Returns the stored bytes of a message, or null when this item has none.</summary>
    byte[]? ReadOriginalMessage(EmailStoreItemReference reference, CancellationToken cancellationToken);
}

/// <summary>A backend that copies attachments to temporary files, or checks its source for changes when it reads an item.</summary>
internal interface IEmailStoreBulkReadBackend : IEmailStoreSessionBackend {
    /// <summary>Temporary files of streamed attachments.</summary>
    EmailStoreReadResources Resources { get; }
    /// <summary>Starts a scope that reads many items, or returns null when single reads never check the whole source.</summary>
    IDisposable? BeginBulkRead(CancellationToken cancellationToken);
}
