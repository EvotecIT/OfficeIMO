using OfficeIMO.Archives;

namespace OfficeIMO.Reader.Zip;

/// <summary>
/// Adds ZIP support to <see cref="OfficeDocumentReaderBuilder"/>.
/// </summary>
public static class OfficeDocumentReaderBuilderZipExtensions {
    /// <summary>
    /// Stable handler identifier for ZIP adapter registration.
    /// </summary>
    public const string HandlerId = "officeimo.reader.zip";

    /// <summary>
    /// Adds ZIP and TAR ingestion, with TAR plain or compressed with gzip, Zstandard, xz or lzip, and single compressed files, to an isolated reader builder.
    /// </summary>
    public static OfficeDocumentReaderBuilder AddZipHandler(
        this OfficeDocumentReaderBuilder builder,
        ArchiveTraversalOptions? zipOptions = null,
        ReaderZipOptions? readerZipOptions = null,
        bool replaceExisting = false) {
        ArgumentNullException.ThrowIfNull(builder);
        ReaderHandlerRegistration registration = CreateRegistration(zipOptions, readerZipOptions);
        return builder.AddHandler(registration, replaceExisting);
    }

    private static ReaderHandlerRegistration CreateRegistration(
        ArchiveTraversalOptions? zipOptions,
        ReaderZipOptions? readerZipOptions) {
        ArchiveTraversalOptions? registeredZipOptions = Clone(zipOptions);
        ReaderZipOptions? registeredReaderZipOptions = Clone(readerZipOptions);
        return new ReaderHandlerRegistration {
            Origin = ReaderHandlerOrigin.OfficeIMO,
            Id = HandlerId,
            DisplayName = "ZIP Reader Adapter",
            Description = "Modular archive adapter that traverses ZIP, plain and compressed TAR, and single gzip, Zstandard, xz and lzip inputs and emits Reader chunks.",
            Kind = ReaderInputKind.Zip,
            Extensions = new[] { ".zip", ".tar", ".tgz", ".gz", ".tzst", ".zst", ".txz", ".xz", ".tlz", ".lz" },
            ReadPath = (path, readerOptions, ct) => ZipReaderAdapter.Read(
                zipPath: path,
                readerOptions: readerOptions,
                zipOptions: Clone(registeredZipOptions),
                readerZipOptions: Clone(registeredReaderZipOptions),
                cancellationToken: ct),
            ReadStream = (stream, sourceName, readerOptions, ct) => ZipReaderAdapter.Read(
                zipStream: stream,
                sourceName: sourceName,
                readerOptions: readerOptions,
                zipOptions: Clone(registeredZipOptions),
                readerZipOptions: Clone(registeredReaderZipOptions),
                cancellationToken: ct)
        };
    }

    private static ArchiveTraversalOptions? Clone(ArchiveTraversalOptions? options) {
        if (options == null) return null;
        return new ArchiveTraversalOptions {
            OperationBudget = options.OperationBudget, ZipLegacyCodePage = options.ZipLegacyCodePage, ZipPassword = options.ZipPassword,
            MaxEntries = options.MaxEntries,
            MaxPhysicalEntries = options.MaxPhysicalEntries,
            MaxArchiveBytes = options.MaxArchiveBytes,
            MaxWarnings = options.MaxWarnings,
            MaxDepth = options.MaxDepth,
            MaxTotalUncompressedBytes = options.MaxTotalUncompressedBytes,
            MaxEntryUncompressedBytes = options.MaxEntryUncompressedBytes,
            MaxCompressionRatio = options.MaxCompressionRatio,
            IncludeDirectoryEntries = options.IncludeDirectoryEntries,
            DeterministicOrder = options.DeterministicOrder
        };
    }

    private static ReaderZipOptions? Clone(ReaderZipOptions? options) {
        if (options == null) return null;
        return new ReaderZipOptions {
            ReadNestedZipEntries = options.ReadNestedZipEntries,
            MaxNestedDepth = options.MaxNestedDepth,
            MaxNestedArchiveBytes = options.MaxNestedArchiveBytes
        };
    }
}
