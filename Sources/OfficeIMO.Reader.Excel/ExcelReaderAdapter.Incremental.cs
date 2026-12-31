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
        IReadOnlyList<string>? warnings = Combine(sourceWarnings, BuildSourceWarnings(document));
        bool any = false;
        foreach (var chunk in Extract(document, reader, path, readerOptions, options, warnings, cancellationToken)) {
            any = true;
            yield return chunk;
        }
        if (any || warnings is not { Count: > 0 }) yield break;
        // Only chunks carry warnings here, so an empty workbook needs one for them.
        yield return new ReaderChunk {
            Id = "excel-" + Path.GetFileName(path) + "-warnings",
            Kind = ReaderInputKind.Excel,
            Location = new ReaderLocation { Path = path },
            Text = string.Empty,
            Warnings = warnings
        };
    }
}
