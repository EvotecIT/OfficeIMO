using OfficeIMO.Email.AddressBook;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Data;

/// <summary>Owner-level read limits and finite metadata samples for a local email-data inspection.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailDataInspectionOptions {
    private EmailDataOpenOptions _openOptions = CreateInspectionOpenOptions();

    /// <summary>
    /// Limits applied before each format reader opens the artifact. The default is tighter than <see cref="EmailDataOpenOptions"/>:
    /// small inputs, no attachment content and no embedded messages.
    /// </summary>
    public EmailDataOpenOptions OpenOptions { get => _openOptions; set => _openOptions = value ?? throw new ArgumentNullException(nameof(value)); }
    /// <summary>Maximum rows retained in each sampled metadata collection.</summary>
    public int MaxSamples { get; set; } = 64;
    /// <summary>Maximum UTF-16 units in each metadata preview, without splitting surrogate pairs.</summary>
    public int MaxPreviewCharacters { get; set; } = 256;
    /// <summary>Maximum envelope headers scanned for transport signature names.</summary>
    public int MaxHeadersInspected { get; set; } = 10000;

    private static EmailDataOpenOptions CreateInspectionOpenOptions() => new EmailDataOpenOptions {
        Email = new EmailLoadOptions {
            MaxInputBytes = 16L * 1024 * 1024, MaxDecodedPropertyBytes = 16L * 1024 * 1024,
            IncludeAttachmentContent = false, IncludeEmbeddedMessages = false
        },
        ContentLines = new ContentLineLoadOptions { MaxComponents = 10000, MaxProperties = 100000 },
        Store = new EmailStoreReaderOptions {
            MaxInputBytes = 4L * 1024 * 1024 * 1024, MaxNodeCount = 1000000, MaxFolderCount = 1000, MaxItemCount = 10000,
            MaxDecodedPropertyBytesPerItem = 16L * 1024 * 1024, RetainAttachmentContent = false,
            MaxArchiveEntries = 10000, MaxArchiveEntryBytes = 16L * 1024 * 1024,
            MaxArchiveDecodedBytes = 256L * 1024 * 1024, MaxXmlCharactersPerItem = 16L * 1024 * 1024,
            MaxMessageBytes = 16L * 1024 * 1024, MaxDirectoryFileCount = 10000,
            MaxDecodedTableBytes = 256L * 1024 * 1024
        },
        AddressBook = new OfflineAddressBookReaderOptions {
            MaxInputBytes = 64L * 1024 * 1024, MaxDiscoveredFiles = 64, MaxDeclaredEntries = 1000000,
            RetainRawPropertyBytes = false, MaxDirectoryEntries = 10000
        },
        UseStreamingEmailReader = true
    };

    internal EmailDataInspectionOptions Validated() {
        if (MaxSamples <= 0 || MaxSamples > 1000) throw new ArgumentOutOfRangeException(nameof(MaxSamples));
        if (MaxPreviewCharacters <= 0 || MaxPreviewCharacters > 1024) throw new ArgumentOutOfRangeException(nameof(MaxPreviewCharacters));
        if (MaxHeadersInspected <= 0 || MaxHeadersInspected > 100000) throw new ArgumentOutOfRangeException(nameof(MaxHeadersInspected));
        _openOptions.Validated();
        return this;
    }

}
