using System.Data.Common;
using OfficeIMO.Data;
using OfficeIMO.Excel;

namespace OfficeIMO.Data.Conversions;

/// <summary>
/// The XLSX, XLSB and XLS provider for <see cref="DataConversion.Convert(Stream, DataFormat, Stream, DataFormat, DataConversionOptions?, CancellationToken)"/>.
/// Add <see cref="Provider"/> to <see cref="DataConversionOptions.Formats"/>.
/// </summary>
public static class ExcelDataFormats {
    /// <summary>Gets the provider that reads and writes XLSX (with XLSM, XLTX, XLTM and XLAM input), XLSB and XLS.</summary>
    public static OfficeTableFormat Provider { get; } = new ExcelTableFormat();

    private sealed class ExcelTableFormat : OfficeTableFormat {
        private static readonly string[] Names = { "xlsx", "xlsb", "xls" };

        public override IReadOnlyList<string> Formats => Names;

        public override IReadOnlyList<string> ReadTableNames(Stream input, string format, CancellationToken cancellationToken) {
            long start = input.Position;
            try {
                using ExcelWorkbookDataReader probe = ExcelDocument.OpenReader(input, new ExcelReaderOptions { CancellationToken = cancellationToken });
                return probe.SheetNames;
            } finally {
                input.Position = start;
            }
        }

        public override DbDataReader OpenReader(Stream input, string format, OfficeTableReadRequest request, CancellationToken cancellationToken) {
            if (request.Range != null && !ExcelA1.TryParseRange(request.Range, out _, out _, out _, out _))
                throw ExcelDataConversions.RequestInvalid("Range '" + request.Range + "' is not an A1 range such as A1:C20.", "Data");
            return ExcelDocument.OpenReader(input, new ExcelReaderOptions {
                SheetName = request.Table, A1Range = request.Range, HasHeaderRow = request.HasHeaderRow, InferSchema = request.InferTypes, CancellationToken = cancellationToken
            });
        }

        public override IReadOnlyList<OfficeDiagnostic> Write(Stream output, string format, IEnumerable<OfficeTable> tables, CancellationToken cancellationToken) {
            ExcelFileFormat target = Parse(format);
            if (target == ExcelFileFormat.Xlsx) {
                WriteXlsx(output, tables, cancellationToken);
                return Array.Empty<OfficeDiagnostic>();
            }

            // The streaming writer produces XLSX; other formats are saved from it.
            using var buffer = new MemoryStream();
            WriteXlsx(buffer, tables, cancellationToken);
            buffer.Position = 0;
            using ExcelDocument workbook = ExcelDocument.Load(buffer);
            workbook.Save(output, new ExcelSaveOptions { Format = target });
            return Array.Empty<OfficeDiagnostic>();
        }

        public override IReadOnlyList<OfficeDiagnostic>? Convert(Stream input, string source, Stream output, string target, CancellationToken cancellationToken) {
            if (string.Equals(source, target, StringComparison.OrdinalIgnoreCase)) {
                input.CopyTo(output, 81920);
                return Array.Empty<OfficeDiagnostic>();
            }

            using ExcelDocument workbook = ExcelDocument.Load(input, new ExcelLoadOptions(), out OfficeConversionReport loaded);
            cancellationToken.ThrowIfCancellationRequested();
            workbook.Save(output, new ExcelSaveOptions { Format = Parse(target) });
            return loaded.Diagnostics;
        }

        private static void WriteXlsx(Stream output, IEnumerable<OfficeTable> tables, CancellationToken cancellationToken) {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            ExcelWorkbookWriter? writer = null;
            try {
                foreach (OfficeTable table in tables) {
                    writer ??= ExcelDocument.CreateWriter(output, new ExcelWriterOptions { IncludeHeaders = table.IncludeHeader }, leaveOpen: true);
                    // Structured data reports what a cell cannot hold through its conversion context.
                    DbDataReader cells = table.Rows is StructuredDataReader rows ? new ExcelValueReader(rows) : table.Rows;
                    writer.WriteTable(ExcelDataConversions.SheetName(table.Name, used), cells, cancellationToken);
                }

                writer ??= ExcelDocument.CreateWriter(output, leaveOpen: true);
            } finally {
                writer?.Dispose();
            }
        }

        private static ExcelFileFormat Parse(string format) => format.ToLowerInvariant() switch {
            "xlsx" => ExcelFileFormat.Xlsx,
            "xlsb" => ExcelFileFormat.Xlsb,
            "xls" => ExcelFileFormat.Xls,
            _ => throw new NotSupportedException("The Excel provider does not write '" + format + "'.")
        };
    }
}
