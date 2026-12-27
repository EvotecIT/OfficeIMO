using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>An email or typed Outlook item located within a store folder.</summary>
public sealed class EmailStoreItem {
    // Eager readers retain their measured decoded-byte ledger so narrower later reads can reject without re-decoding.
    internal long? DecodedPropertyBytes { get; set; }
    internal EmailStoreItem(string id, string folderId, EmailDocument document,
        bool isAssociated = false, bool isOrphaned = false,
        EmailStoreItemReadParts loadedParts = EmailStoreItemReadParts.All,
        EmailStoreFormat format = EmailStoreFormat.Unknown,
        EmailStoreItemSummary? summary = null) {
        Id = new EmailStoreItemId(id);
        FolderId = new EmailStoreFolderId(folderId);
        Document = document ?? throw new ArgumentNullException(nameof(document));
        IsAssociated = isAssociated;
        IsOrphaned = isOrphaned;
        LoadedParts = loadedParts;
        ContentAvailability = EmailStoreItemContentAvailability.Create(
            format, document, loadedParts, summary);
    }

    /// <summary>What the item lost when it was read. The writers only see the result, so an export adds these for each item.</summary>
    internal IReadOnlyList<EmailDiagnostic> SourceLosses { get; set; } = Array.Empty<EmailDiagnostic>();

    /// <summary>The stored bytes of the message, when the read asked for them. They live as long as this item.</summary>
    internal byte[]? OriginalMessage { get; set; }

    /// <summary>Stable source identifier.</summary>
    public EmailStoreItemId Id { get; }

    /// <summary>Containing folder identifier.</summary>
    public EmailStoreFolderId FolderId { get; }

    /// <summary>Format-neutral projected item.</summary>
    public EmailDocument Document { get; }

    /// <summary>True for folder-associated information (FAI), such as views and folder settings.</summary>
    public bool IsAssociated { get; }

    /// <summary>True when the item was recovered from the NBT but is absent from the folder contents tables.</summary>
    public bool IsOrphaned { get; }

    /// <summary>
    /// Parts projected by the backend. A materializing backend can return more than the caller requested.
    /// </summary>
    public EmailStoreItemReadParts LoadedParts { get; }

    /// <summary>Local availability and partial-cache signals for the requested parts.</summary>
    public EmailStoreItemContentAvailability ContentAvailability { get; }
}
