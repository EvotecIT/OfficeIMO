using OfficeIMO.Legacy;
using OfficeIMO.Reader.FormatInternals;
using OfficeIMO.Excel.Legacy;

namespace OfficeIMO.Reader.Excel;

internal static class LegacySpreadsheetReaderAdapter {
    internal static SpreadsheetImportOptions? Clone(SpreadsheetImportOptions? source) {
        if (source == null) return null;
        return new SpreadsheetImportOptions {
            MaxInputBytes = source.MaxInputBytes,
            Limits = (source.Limits ?? new LegacyImportLimits()).Clone(),
            FormatHint = source.FormatHint,
            SourceName = source.SourceName,
            RequireStructured = source.RequireStructured,
            TextEncoding = source.TextEncoding == null ? null : (System.Text.Encoding)source.TextEncoding.Clone()
        };
    }

    internal static OfficeDocumentReadResult ReadDocument(string path, ReaderOptions readerOptions, ReaderExcelOptions options,
        SpreadsheetImportOptions? importOptions, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        using SpreadsheetImportResult imported = NativeReaderAdmission.Load(() => SpreadsheetImporter.Import(path, Prepare(importOptions, path, readerOptions), cancellationToken));
        return ExcelReaderAdapter.Project(imported.Value, path, readerOptions, options, cancellationToken, BuildWarnings(imported));
    }

    internal static OfficeDocumentReadResult ReadDocument(Stream stream, string? sourceName, ReaderOptions readerOptions, ReaderExcelOptions options,
        SpreadsheetImportOptions? importOptions, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string logicalName = string.IsNullOrWhiteSpace(sourceName) ? "legacy-workbook" : sourceName!;
        using SpreadsheetImportResult imported = NativeReaderAdmission.Load(() => SpreadsheetImporter.Import(stream, Prepare(importOptions, sourceName, readerOptions), cancellationToken));
        return ExcelReaderAdapter.Project(imported.Value, logicalName, readerOptions, options, cancellationToken, BuildWarnings(imported));
    }

    internal static bool Probe(Stream stream, string? sourceName, ReaderOptions readerOptions,
        SpreadsheetImportOptions? importOptions, CancellationToken cancellationToken) {
        if (!stream.CanSeek) return false;
        long position = stream.Position;
        try {
            SpreadsheetImportOptions configured = Prepare(importOptions, sourceName, readerOptions);
            long remaining = stream.Length - position;
            if (remaining < 0 || remaining > configured.MaxInputBytes || remaining > int.MaxValue) return false;
            var data = new byte[(int)remaining];
            int total = 0;
            while (total < data.Length) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = stream.Read(data, total, data.Length - total);
                if (read == 0) break;
                total += read;
            }
            if (total != data.Length) return false;
            SpreadsheetImporter.Detect(data, configured, cancellationToken);
            return true;
        } catch (OperationCanceledException) {
            throw;
        } catch (InvalidDataException) {
            return false;
        } catch (OfficeLimitExceededException exception) when (NativeReaderAdmission.IsLegacyContentLimit(exception)) {
            return false;
        } catch (OfficeLimitExceededException exception) {
            throw NativeReaderAdmission.TranslateLimit(exception);
        } catch (IOException) {
            return false;
        } catch (NotSupportedException) {
            return false;
        } finally {
            stream.Position = position;
        }
    }

    private static SpreadsheetImportOptions Prepare(SpreadsheetImportOptions? source, string? sourceName, ReaderOptions readerOptions) {
        LegacyImportLimits limits = (source?.Limits ?? new LegacyImportLimits()).Clone();
        long maxInputBytes = source?.MaxInputBytes ?? new SpreadsheetImportOptions().MaxInputBytes;
        if (readerOptions.MaxInputBytes.HasValue) {
            maxInputBytes = Math.Min(maxInputBytes, Math.Min(int.MaxValue, readerOptions.MaxInputBytes.Value));
        }
        return new SpreadsheetImportOptions {
            MaxInputBytes = maxInputBytes,
            Limits = limits,
            FormatHint = source?.FormatHint,
            SourceName = string.IsNullOrWhiteSpace(source?.SourceName) ? sourceName : source!.SourceName,
            RequireStructured = source?.RequireStructured ?? false,
            TextEncoding = source?.TextEncoding ?? readerOptions.TextEncoding
        };
    }

    private static IReadOnlyList<string> BuildWarnings(SpreadsheetImportResult imported) {
        var warnings = new List<string> { $"Legacy import quality: {imported.Report.Quality}; profile: {imported.Detection.ProfileId}." };
        warnings.AddRange(imported.Report.Findings.Select(static finding => finding.Code + ": " + finding.Message));
        return warnings;
    }
}
