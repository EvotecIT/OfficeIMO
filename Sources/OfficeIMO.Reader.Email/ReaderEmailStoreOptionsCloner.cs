using OfficeIMO.Email.Store;
using System.Text;

namespace OfficeIMO.Reader.Email;

internal static class ReaderEmailStoreOptionsCloner {
    internal static ReaderEmailStoreOptions CloneOrDefault(ReaderEmailStoreOptions? options) {
        var policy = options?.ConcealedTextPolicy ?? OfficeIMO.Email.EmailConcealedTextPolicy.Preserve;
        if (!Enum.IsDefined(typeof(OfficeIMO.Email.EmailConcealedTextPolicy), policy)) throw new ArgumentOutOfRangeException(nameof(options.ConcealedTextPolicy));
        return new ReaderEmailStoreOptions {
            ConcealedTextPolicy = policy,
            StoreOptions = CloneStoreOptions(options?.StoreOptions ?? EmailStoreReaderOptions.Defaults),
            Query = CloneQuery(options?.Query),
            ItemReadOptions = CloneItemReadOptions(options?.ItemReadOptions),
            StreamAttachmentContent = options?.StreamAttachmentContent ?? true,
            MaxItems = options?.MaxItems ?? 1_000,
            ContinueOnItemError = options?.ContinueOnItemError ?? true,
            ComputeSourceHash = options?.ComputeSourceHash ?? false
        };
    }

    internal static EmailStoreReaderOptions CreateEffective(
        ReaderEmailStoreOptions options,
        ReaderOptions readerOptions) {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(readerOptions);
        EmailStoreReaderOptions source = options.StoreOptions ?? EmailStoreReaderOptions.Defaults;
        long maxInputBytes = source.MaxInputBytes;
        if (readerOptions.MaxInputBytes.HasValue && readerOptions.MaxInputBytes.Value > 0) {
            maxInputBytes = Math.Min(maxInputBytes, readerOptions.MaxInputBytes.Value);
        }
        return CloneStoreOptions(source, maxInputBytes);
    }

    private static EmailStoreReaderOptions CloneStoreOptions(
        EmailStoreReaderOptions source,
        long? maxInputBytes = null) {
        Encoding passwordEncoding = (Encoding)source.PstPasswordEncoding.Clone();
        return new EmailStoreReaderOptions {
            MaxInputBytes = maxInputBytes ?? source.MaxInputBytes,
            MaxNodeCount = source.MaxNodeCount,
            MaxBTreeDepth = source.MaxBTreeDepth,
            MaxCachedBTreePages = source.MaxCachedBTreePages,
            MaxFolderCount = source.MaxFolderCount,
            MaxItemCount = source.MaxItemCount,
            MaxPropertiesPerItem = source.MaxPropertiesPerItem,
            MaxDecodedPropertyBytesPerItem = source.MaxDecodedPropertyBytesPerItem,
            MaxAttachmentsPerItem = source.MaxAttachmentsPerItem,
            MaxAttachmentBytes = source.MaxAttachmentBytes,
            MaxTotalAttachmentBytes = source.MaxTotalAttachmentBytes,
            RetainAttachmentContent = source.RetainAttachmentContent,
            PstPassword = source.PstPassword,
            PstPasswordEncoding = passwordEncoding,
            IncludeAssociatedItems = source.IncludeAssociatedItems,
            IncludeOrphanedItems = source.IncludeOrphanedItems,
            MaxNestedMessageDepth = source.MaxNestedMessageDepth,
            MaxArchiveEntries = source.MaxArchiveEntries,
            MaxArchiveEntryBytes = source.MaxArchiveEntryBytes,
            MaxArchiveDecodedBytes = source.MaxArchiveDecodedBytes,
            MaxXmlCharactersPerItem = source.MaxXmlCharactersPerItem,
            MaxMessageBytes = source.MaxMessageBytes,
            MaxDirectoryDepth = source.MaxDirectoryDepth,
            MaxDirectoryFileCount = source.MaxDirectoryFileCount,
            MaxDecodedTableBytes = source.MaxDecodedTableBytes,
            MaxDirectoryEntryCount = source.MaxDirectoryEntryCount
        };
    }

    private static EmailStoreItemReadOptions? CloneItemReadOptions(
        EmailStoreItemReadOptions? options) => options == null
        ? null
        : new EmailStoreItemReadOptions {
            Parts = options.Parts,
            MaxDecodedPropertyBytes = options.MaxDecodedPropertyBytes,
            PreferStreamingAttachmentContent = options.PreferStreamingAttachmentContent
        };

    private static EmailStoreQuery? CloneQuery(EmailStoreQuery? query) => query == null
        ? null
        : new EmailStoreQuery(
            query.FolderId,
            query.IncludeDescendants,
            query.IncludeAssociatedItems,
            query.IncludeOrphanedItems,
            query.ItemKind,
            query.SubjectContains,
            query.SenderContains,
            query.Since,
            query.Before,
            query.HasAttachments,
            query.IsRead,
            query.MaxItemsScanned,
            query.MaxResults);
}
