using OfficeIMO.Email;

namespace OfficeIMO.Reader.Email;

internal static class EmailAddressBookReaderAdapter {
    internal static IEnumerable<ReaderChunk> Read(
        string path, ReaderOptions readerOptions,
        ReaderEmailAddressBookOptions adapterOptions, CancellationToken cancellationToken) =>
        EmailAddressBookEntryReader.Read(path, readerOptions, adapterOptions, cancellationToken)
            .SelectMany(result => result.Chunks)
            .ToArray();

    internal static IEnumerable<ReaderChunk> Read(
        Stream stream, string? sourceName, ReaderOptions readerOptions,
        ReaderEmailAddressBookOptions adapterOptions, CancellationToken cancellationToken) =>
        EmailAddressBookEntryReader.Read(stream, NormalizeSourceName(sourceName),
                readerOptions, adapterOptions, cancellationToken)
            .SelectMany(result => result.Chunks)
            .ToArray();

    internal static OfficeDocumentReadResult ReadDocument(
        string path, ReaderOptions readerOptions,
        ReaderEmailAddressBookOptions adapterOptions, CancellationToken cancellationToken) {
        ReaderEmailAddressBookEntryResult[] entries = EmailAddressBookEntryReader.Read(
            path, readerOptions, adapterOptions, cancellationToken).ToArray();
        return CreateDocumentResult(entries, ReaderSource.FromPath(path, adapterOptions.ComputeSourceHash, cancellationToken));
    }

    internal static OfficeDocumentReadResult ReadDocument(
        Stream stream, string? sourceName, ReaderOptions readerOptions,
        ReaderEmailAddressBookOptions adapterOptions, CancellationToken cancellationToken) {
        string logicalName = NormalizeSourceName(sourceName);
        ReaderEmailAddressBookEntryResult[] entries = EmailAddressBookEntryReader.Read(
            stream, logicalName, readerOptions, adapterOptions, cancellationToken).ToArray();
        return CreateDocumentResult(entries, ReaderSource.FromStream(stream, logicalName, "address-book.oab", readerOptions,
            adapterOptions.ComputeSourceHash, cancellationToken));
    }

    private static OfficeDocumentReadResult CreateDocumentResult(
        IReadOnlyList<ReaderEmailAddressBookEntryResult> entries,
        ReaderSource source) {
        ReaderChunk[] chunks = entries.SelectMany(entry => entry.Chunks).ToArray();
        // The entries carry the identity of their address list.
        OfficeDocumentSource documentSource = source.ToDocumentSource();
        documentSource.SourceId = chunks.FirstOrDefault()?.SourceId;
        OfficeDocumentReadResult result = DocumentReaderEngine.CreateDocumentResult(
            chunks,
            ReaderInputKind.Email,
            documentSource,
            new[] { OfficeDocumentReaderBuilderEmailAddressBookExtensions.HandlerId });
        result.Diagnostics = entries.SelectMany(entry => entry.Diagnostics)
            .Select(EmailAddressBookReaderProjection.MapDiagnostic)
            .ToArray();
        result.Metadata = new[] {
            new OfficeDocumentMetadataEntry {
                Id = "oab-projected-entry-count",
                Category = "address-book",
                Name = "ProjectedEntryCount",
                Value = entries.Count.ToString(CultureInfo.InvariantCulture),
                ValueType = "number"
            },
            new OfficeDocumentMetadataEntry {
                Id = "oab-failed-entry-count",
                Category = "address-book",
                Name = "FailedEntryCount",
                Value = entries.Count(entry => !entry.Succeeded).ToString(CultureInfo.InvariantCulture),
                ValueType = "number"
            }
        };
        return result;
    }

    private static string NormalizeSourceName(string? sourceName) =>
        string.IsNullOrWhiteSpace(sourceName) ? "address-book.oab" : sourceName!.Trim();
}
