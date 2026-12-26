namespace OfficeIMO.Email.AddressBook;

public sealed partial class OfflineAddressBook {
    /// <summary>
    /// Inventories OAB components without requiring a readable Full Details file. Legacy version 2/3 indexes and
    /// display templates are classified but remain explicitly non-enumerable.
    /// </summary>
    public static OfflineAddressBookDiscoveryReport Discover(
        string path,
        OfflineAddressBookReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        OfflineAddressBookReaderOptions effective = (options ?? OfflineAddressBookReaderOptions.Defaults).Validated();
        OabDiscoveryResult result = OabFileDiscovery.Discover(path, effective, cancellationToken);
        return new OfflineAddressBookDiscoveryReport(result.Files, result.Diagnostics);
    }

    /// <summary>Inspects one caller-owned seekable component stream without changing its position.</summary>
    public static OfflineAddressBookFileInfo InspectFile(
        Stream stream,
        string sourceName,
        OfflineAddressBookReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OfflineAddressBookReaderOptions effective = (options ?? OfflineAddressBookReaderOptions.Defaults).Validated();
        OabSource source = OabSource.FromStream(stream, sourceName);
        if (source.Length > effective.MaxInputBytes) {
            throw OfflineAddressBookLimit.Exceeded(
                nameof(effective.MaxInputBytes), source.Length, effective.MaxInputBytes, sourceName);
        }
        return OabFileDiscovery.InspectStream(source);
    }
}
