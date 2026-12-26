using OfficeIMO.Reader.FormatInternals;
using OfficeIMO.Excel;

namespace OfficeIMO.Reader.Excel;

internal static partial class ExcelReaderAdapter {
    internal static IEnumerable<ReaderChunk> ReadIncremental(string path, ReaderOptions readerOptions,
        ReaderExcelOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        using ExcelDocument document = LoadForProjection(path, readerOptions, cancellationToken, out var sourceWarnings);
        using ExcelDocumentReader reader = CreateProjectionReader(document, options, cancellationToken);
        options = ResolveSheet(options, reader);
        foreach (var chunk in Extract(document, reader, path, readerOptions, options, Combine(sourceWarnings, BuildDocumentWarnings(document, options)), cancellationToken))
            yield return chunk;
    }
}
