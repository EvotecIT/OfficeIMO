using OfficeIMO.IWork;
using OfficeIMO.IWork.Internal;

namespace OfficeIMO.Reader.IWork;

internal static class IWorkReaderAdapter {
    internal static bool Probe(Stream stream, string? sourceName, ReaderOptions readerOptions,
        ReaderIWorkOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (string.IsNullOrWhiteSpace(sourceName) || !stream.CanSeek) return false;
        if (ExpectedKind(sourceName!) is not { } expectedKind) return false;
        IWorkLoadOptions readOptions = options.ReadOptions ?? new IWorkLoadOptions();
        long maximumPackageBytes = Math.Min(readOptions.MaxPackageBytes,
            readerOptions.MaxInputBytes ?? readOptions.MaxPackageBytes);
        return IWorkContainerProbe.HasSupportedIndex(stream, expectedKind, maximumPackageBytes,
            readOptions.MaxEntryCount, cancellationToken,
            readOptions.MaxEntryBytes);
    }

    internal static OfficeDocumentReadResult ReadDocument(string path, ReaderOptions readerOptions,
        ReaderIWorkOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        IWorkDocumentKind? expected = ExpectedKind(path);
        IWorkLoadOptions bounded = (options.ReadOptions ?? new IWorkLoadOptions()).Snapshot();
        if (readerOptions.MaxInputBytes is long maximumBytes) {
            bounded.MaxPackageBytes = Math.Min(bounded.MaxPackageBytes, maximumBytes);
        }
        ReaderAdapterInputSnapshot? input = Directory.Exists(path) ? null
            : DocumentReaderEngine.ReadAdapterInput(path, readerOptions, cancellationToken,
                bounded.MaxPackageBytes, IWorkContainerReader.OpenPackageFileForRead);
        using IWorkSourceDocument source = input != null
            ? expected.HasValue
                ? IWorkSourceDocument.Load(input.Bytes, expected.Value, bounded, cancellationToken)
                : IWorkSourceDocument.Load(input.Bytes, bounded, cancellationToken)
            : expected.HasValue
                ? IWorkSourceDocument.Load(path, expected.Value, bounded, cancellationToken)
                : IWorkSourceDocument.Load(path, bounded, cancellationToken);
        OfficeDocumentReadResult result = Project(source, path, readerOptions, options, cancellationToken);
        if (source.ContainerKind == IWorkContainerKind.DirectoryBundle) {
            result.Source.LengthBytes = source.ContainerLengthBytes;
            if (readerOptions.ComputeHashes) result.Source.SourceHash = source.ComputePackageContentHash();
        }
        if (input != null) ApplyCapturedSource(result, input, readerOptions.ComputeHashes);
        return result;
    }

    internal static OfficeDocumentReadResult ReadDocument(Stream stream, string? sourceName,
        ReaderOptions readerOptions, ReaderIWorkOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string logicalName = string.IsNullOrWhiteSpace(sourceName)
            ? "document.pages" : sourceName!.Trim();
        IWorkDocumentKind? expected = ExpectedKind(logicalName);
        IWorkLoadOptions bounded = (options.ReadOptions ?? new IWorkLoadOptions()).Snapshot();
        ReaderAdapterInputSnapshot input = DocumentReaderEngine.ReadAdapterInput(stream, logicalName,
            readerOptions, cancellationToken, bounded.MaxPackageBytes);
        using IWorkSourceDocument source = expected.HasValue
            ? IWorkSourceDocument.Load(input.Bytes, expected.Value, bounded, cancellationToken)
            : IWorkSourceDocument.Load(input.Bytes, bounded, cancellationToken);
        OfficeDocumentReadResult result = Project(source, logicalName, readerOptions, options, cancellationToken);
        ApplyCapturedSource(result, input, readerOptions.ComputeHashes);
        return result;
    }

    private static void ApplyCapturedSource(OfficeDocumentReadResult result, ReaderAdapterInputSnapshot input, bool computeHashes) {
        result.Source = input.Source;
        foreach (ReaderChunk chunk in result.Chunks) DocumentReaderEngine.ApplyAdapterSource(chunk, input, computeHashes);
    }

    private static IWorkDocumentKind? ExpectedKind(string name) =>
        Path.GetExtension(name).ToLowerInvariant() switch {
            ".pages" => IWorkDocumentKind.Pages,
            ".numbers" => IWorkDocumentKind.Numbers,
            ".key" => IWorkDocumentKind.Keynote,
            _ => null
        };

    private static OfficeDocumentReadResult Project(IWorkSourceDocument source, string path,
        ReaderOptions readerOptions, ReaderIWorkOptions options,
        CancellationToken cancellationToken) {
        var result = new OfficeDocumentReadResult {
            Kind = ReaderInputKind.IWork,
            Source = new OfficeDocumentSource { Path = path },
            CapabilitiesUsed = new[] { "officeimo.reader.iwork", "officeimo.iwork.semantic-source" }
        };
        ReaderIWorkOptions destinationOptions = options.Clone();
        destinationOptions.ReadOptions = source.Options;
        var projection = new IWorkReadProjection(result, path, readerOptions, destinationOptions,
            cancellationToken);
        switch (source.Kind) {
            case IWorkDocumentKind.Pages:
                projection.AddPages(source.ReadPages());
                break;
            case IWorkDocumentKind.Numbers:
                projection.AddNumbers(source.ReadNumbers());
                break;
            case IWorkDocumentKind.Keynote:
                projection.AddKeynote(source.ReadKeynote());
                break;
            default:
                throw new InvalidDataException("Unsupported iWork document kind.");
        }
        cancellationToken.ThrowIfCancellationRequested();
        projection.Complete(source);
        return result;
    }
}
