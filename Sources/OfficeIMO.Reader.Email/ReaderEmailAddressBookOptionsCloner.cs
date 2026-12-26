using OfficeIMO.Email.AddressBook;

namespace OfficeIMO.Reader.Email;

internal static class ReaderEmailAddressBookOptionsCloner {
    internal static ReaderEmailAddressBookOptions CloneOrDefault(ReaderEmailAddressBookOptions? options) =>
        new ReaderEmailAddressBookOptions {
            AddressBookOptions = options?.AddressBookOptions,
            AddressListId = options?.AddressListId,
            Query = options?.Query?.Clone(),
            MaxEntries = options?.MaxEntries ?? 10_000,
            ContinueOnEntryError = options?.ContinueOnEntryError ?? true,
            IncludeMembershipValues = options?.IncludeMembershipValues ?? false,
            MaxMultiValueItems = options?.MaxMultiValueItems ?? 100,
            ComputeSourceHash = options?.ComputeSourceHash ?? false
        };

    internal static OfflineAddressBookReaderOptions CreateEffective(
        ReaderEmailAddressBookOptions options, ReaderOptions readerOptions) {
        OfflineAddressBookReaderOptions source = options.AddressBookOptions ?? OfflineAddressBookReaderOptions.Defaults;
        long maxInput = readerOptions.MaxInputBytes.HasValue
            ? Math.Min(source.MaxInputBytes, readerOptions.MaxInputBytes.Value)
            : source.MaxInputBytes;
        return new OfflineAddressBookReaderOptions {
            MaxInputBytes = maxInput,
            MaxDiscoveredFiles = source.MaxDiscoveredFiles,
            MaxDirectoryDepth = source.MaxDirectoryDepth,
            MaxMetadataBytes = source.MaxMetadataBytes,
            MaxPropertiesPerTable = source.MaxPropertiesPerTable,
            MaxRecordBytes = source.MaxRecordBytes,
            MaxStringBytes = source.MaxStringBytes,
            MaxBinaryBytes = source.MaxBinaryBytes,
            MaxValuesPerProperty = source.MaxValuesPerProperty,
            MaxDeclaredEntries = source.MaxDeclaredEntries,
            String8CodePage = source.String8CodePage,
            RetainRawPropertyBytes = source.RetainRawPropertyBytes,
            MaxDirectoryEntries = source.MaxDirectoryEntries
        };
    }

    internal static OfflineAddressBookSearchQuery CreateEffectiveQuery(
        OfflineAddressBookSearchQuery query, ReaderEmailAddressBookOptions options) {
        OfflineAddressBookSearchQuery copy = query.Clone();
        copy.AddressListId = options.AddressListId ?? query.AddressListId;
        copy.MaxResults = Math.Min(query.MaxResults, options.MaxEntries);
        return copy;
    }
}
