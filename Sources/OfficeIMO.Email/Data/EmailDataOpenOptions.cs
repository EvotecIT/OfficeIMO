using OfficeIMO.Email.AddressBook;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Data;

/// <summary>Per-format limits for <see cref="EmailDataArtifact.Open(string, EmailDataOpenOptions?, CancellationToken)"/>.</summary>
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
    /// Returns options for inspecting an untrusted file. The limits are tighter than the defaults: small inputs, no attachment
    /// content and no embedded messages.
    /// </summary>
    public static EmailDataOpenOptions CreateForInspection() => new EmailDataOpenOptions {
        Email = new EmailLoadOptions {
            MaxInputBytes = 16L * 1024 * 1024, MaxDecodedPropertyBytes = 16L * 1024 * 1024,
            ContentStorage = EmailReadContentStorage.TemporaryFiles,
            IncludeAttachmentContent = false, IncludeEmbeddedMessages = false
        },
        ContentLines = new ContentLineLoadOptions { MaxComponents = 10000, MaxProperties = 100000 },
        Store = new EmailStoreReaderOptions {
            MaxInputBytes = 4L * 1024 * 1024 * 1024, MaxNodes = 1000000, MaxFolders = 1000, MaxItems = 10000,
            MaxDecodedPropertyBytes = 16L * 1024 * 1024, RetainAttachmentContent = false,
            MaxArchiveEntries = 10000, MaxArchiveEntryBytes = 16L * 1024 * 1024,
            MaxArchiveDecodedBytes = 256L * 1024 * 1024, MaxXmlCharactersPerItem = 16L * 1024 * 1024,
            MaxMessageBytes = 16L * 1024 * 1024, MaxDirectoryFiles = 10000,
            MaxDecodedTableBytes = 256L * 1024 * 1024
        },
        AddressBook = new OfflineAddressBookReaderOptions {
            MaxInputBytes = 64L * 1024 * 1024, MaxDiscoveredFiles = 64, MaxDeclaredEntries = 1000000,
            RetainRawPropertyBytes = false, MaxDirectoryEntries = 10000
        }
    };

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
