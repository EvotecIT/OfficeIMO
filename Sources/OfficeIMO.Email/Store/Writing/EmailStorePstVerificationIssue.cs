namespace OfficeIMO.Email.Store;

/// <summary>One folder or item that did not match when a written PST was opened again and compared.</summary>
public sealed class EmailStorePstVerificationIssue {
    private EmailStorePstVerificationIssue(string code, bool isAssociated, IReadOnlyList<EmailSemanticDifference> differences) {
        Code = code;
        IsAssociated = isAssociated;
        Differences = differences;
    }

    internal static EmailStorePstVerificationIssue ForItem(string sourceItemId, string destinationItemId,
        bool isAssociated, string code, IReadOnlyList<EmailSemanticDifference> differences) =>
        new EmailStorePstVerificationIssue(code, isAssociated, differences) {
            SourceItemId = new EmailStoreItemId(sourceItemId),
            DestinationItemId = new EmailStoreItemId(destinationItemId)
        };

    internal static EmailStorePstVerificationIssue ForFolder(string? sourceFolderId, string destinationFolderId, string code) =>
        new EmailStorePstVerificationIssue(code, isAssociated: false, Array.Empty<EmailSemanticDifference>()) {
            SourceFolderId = sourceFolderId == null ? null : new EmailStoreFolderId(sourceFolderId),
            DestinationFolderId = new EmailStoreFolderId(destinationFolderId)
        };

    /// <summary>Item identifier in the source, or in the transaction for a new item. Null when the finding is about a folder.</summary>
    public EmailStoreItemId? SourceItemId { get; private set; }

    /// <summary>Item identifier in the written PST. Null when the finding is about a folder.</summary>
    public EmailStoreItemId? DestinationItemId { get; private set; }

    /// <summary>Folder identifier in the source, or in the transaction for a new folder. Null when the finding is about an item or an unexpected folder.</summary>
    public EmailStoreFolderId? SourceFolderId { get; private set; }

    /// <summary>Folder identifier in the written PST. Null when the finding is about an item.</summary>
    public EmailStoreFolderId? DestinationFolderId { get; private set; }

    /// <summary>Whether the item is folder-associated information.</summary>
    public bool IsAssociated { get; }

    /// <summary>Stable issue code.</summary>
    public string Code { get; }

    /// <summary>Paths of the differences, without their values, when both items could be read.</summary>
    public IReadOnlyList<EmailSemanticDifference> Differences { get; }
}
