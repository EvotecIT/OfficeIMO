using OfficeIMO.Email.AddressBook;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Data;

/// <summary>Per-format limits for <see cref="EmailDataArtifact.Open"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailDataOpenOptions {
    private EmailLoadOptions _email = new EmailLoadOptions();
    private ContentLineLoadOptions _contentLines = new ContentLineLoadOptions();
    private EmailStoreReaderOptions _store = new EmailStoreReaderOptions();
    private OfflineAddressBookReaderOptions _addressBook = new OfflineAddressBookReaderOptions();

    internal static EmailDataOpenOptions Defaults { get; } = new EmailDataOpenOptions();

    /// <summary>Limits used by the individual email artifact reader.</summary>
    public EmailLoadOptions Email { get => _email; set => _email = value ?? throw new ArgumentNullException(nameof(value)); }
    /// <summary>Limits used by the iCalendar and vCard readers.</summary>
    public ContentLineLoadOptions ContentLines { get => _contentLines; set => _contentLines = value ?? throw new ArgumentNullException(nameof(value)); }
    /// <summary>Limits used by mailbox-store sessions.</summary>
    public EmailStoreReaderOptions Store { get => _store; set => _store = value ?? throw new ArgumentNullException(nameof(value)); }
    /// <summary>Limits used by OAB inspection and sessions.</summary>
    public OfflineAddressBookReaderOptions AddressBook { get => _addressBook; set => _addressBook = value ?? throw new ArgumentNullException(nameof(value)); }
    /// <summary>Optional explicit owner for ambiguous paths or extension-free content.</summary>
    public EmailDataArtifactKind? ExpectedKind { get; set; }
    /// <summary>
    /// Whether individual EML/MSG/OFT/TNEF payloads use file-backed streaming reads. The default full read preserves
    /// the existing protected-artifact pass-through contract.
    /// </summary>
    public bool UseStreamingEmailReader { get; set; }

    internal EmailDataOpenOptions Validated() {
        if (ExpectedKind == EmailDataArtifactKind.Unknown)
            throw new ArgumentOutOfRangeException(nameof(ExpectedKind));
        _email.Validated();
        _contentLines.Validated();
        _store.Validated();
        _addressBook.Validated();
        return this;
    }

}
