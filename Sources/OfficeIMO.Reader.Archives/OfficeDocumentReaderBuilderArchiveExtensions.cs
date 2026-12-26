using OfficeIMO.Archives;

namespace OfficeIMO.Reader.Archives;

/// <summary>
/// Adds archive support to <see cref="OfficeDocumentReaderBuilder"/>.
/// </summary>
public static class OfficeDocumentReaderBuilderArchiveExtensions {
    /// <summary>
    /// Stable handler identifier for archive adapter registration.
    /// </summary>
    public const string HandlerId = "officeimo.reader.archives";

    /// <summary>
    /// Adds archive ingestion to an isolated reader builder: ZIP, 7z, RAR5, Microsoft Cabinet, XAR, ar, cpio, ISO 9660, WIM, TAR plain or compressed with gzip,
    /// Zstandard, xz, lzip, LZ4, bzip2 or Unix compress, single compressed files and, when <see cref="ReaderArchiveOptions.ReadInstallerPackages"/> is
    /// set, Windows Installer packages. Nested archives of these kinds are read through the same limits.
    /// </summary>
    public static OfficeDocumentReaderBuilder AddArchiveHandler(
        this OfficeDocumentReaderBuilder builder,
        ReaderArchiveOptions? options = null,
        bool replaceExisting = false) {
        ArgumentNullException.ThrowIfNull(builder);
        ReaderHandlerRegistration registration = CreateRegistration(options?.Traversal, options);
        return builder.AddHandler(registration, replaceExisting);
    }

    private static ReaderHandlerRegistration CreateRegistration(
        ArchiveTraversalOptions? traversalOptions,
        ReaderArchiveOptions? readerArchiveOptions) {
        ArchiveTraversalOptions? registeredTraversalOptions = Clone(traversalOptions);
        ReaderArchiveOptions? registeredReaderArchiveOptions = Clone(readerArchiveOptions);
        return new ReaderHandlerRegistration {
            Origin = ReaderHandlerOrigin.OfficeIMO,
            Id = HandlerId,
            DisplayName = "Archive Reader Adapter",
            Description = "Modular archive adapter that reads ZIP, 7z, RAR5, CAB, ar, cpio, plain and compressed TAR, single compressed files and optionally MSI packages, including nested archives, and emits Reader chunks.",
            Kind = ReaderInputKind.Zip,
            Extensions = Extensions(registeredReaderArchiveOptions),
            ReadPath = (path, readerOptions, ct) => ArchiveReaderAdapter.Read(
                zipPath: path,
                readerOptions: readerOptions,
                zipOptions: Clone(registeredTraversalOptions),
                readerArchiveOptions: Clone(registeredReaderArchiveOptions),
                cancellationToken: ct),
            ReadStream = (stream, sourceName, readerOptions, ct) => ArchiveReaderAdapter.Read(
                zipStream: stream,
                sourceName: sourceName,
                readerOptions: readerOptions,
                zipOptions: Clone(registeredTraversalOptions),
                readerArchiveOptions: Clone(registeredReaderArchiveOptions),
                cancellationToken: ct)
        };
    }

    private static ArchiveTraversalOptions? Clone(ArchiveTraversalOptions? options) {
        if (options == null) return null;
        return new ArchiveTraversalOptions {
            MaxSelectedEntryCount = options.MaxSelectedEntryCount,
            MaxDiagnostics = options.MaxDiagnostics,
            MaxPathDepth = options.MaxPathDepth,
            MaxExpandedBytes = options.MaxExpandedBytes,
            MaxEntryBytes = options.MaxEntryBytes,
            MaxCompressionRatio = options.MaxCompressionRatio,
            IncludeDirectories = options.IncludeDirectories,
            DeterministicOrder = options.DeterministicOrder,
            IncludeFile = options.IncludeFile
        };
    }

    private static ReaderArchiveOptions? Clone(ReaderArchiveOptions? options) {
        if (options == null) return null;
        return new ReaderArchiveOptions {
            ReadNestedArchives = options.ReadNestedArchives,
            MaxNestedDepth = options.MaxNestedDepth,
            MaxNestedArchiveBytes = options.MaxNestedArchiveBytes,
            ReadInstallerPackages = options.ReadInstallerPackages,
            OperationBudget = options.OperationBudget,
            Password = options.Password,
            ZipLegacyCodePage = options.ZipLegacyCodePage,
            TarLegacyCodePage = options.TarLegacyCodePage,
            MaxInputBytes = options.MaxInputBytes,
            MaxEntryCount = options.MaxEntryCount,
            Traversal = Clone(options.Traversal)
        };
    }

    private static string[] Extensions(ReaderArchiveOptions? options) {
        var extensions = new List<string> { ".zip", ".7z", ".rar", ".cab", ".tar", ".tgz", ".gz", ".tzst", ".zst", ".txz", ".xz", ".tlz", ".lz", ".lz4", ".bz2", ".br", ".tbz", ".tbz2", ".z", ".taz", ".a", ".ar", ".deb", ".rpm", ".xar", ".pkg", ".mpkg", ".xip", ".cpio", ".iso", ".wim" };
        if (options?.ReadInstallerPackages == true) extensions.Add(".msi");
        return extensions.ToArray();
    }
}
