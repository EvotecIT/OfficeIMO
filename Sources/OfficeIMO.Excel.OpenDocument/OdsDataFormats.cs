using System.Data.Common;
using OfficeIMO.Data;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

/// <summary>
/// The ODS provider for structured-data conversion: add <see cref="Provider"/> to
/// <c>DataConversionOptions.Formats</c> to convert OpenDocument spreadsheets to and from JSON, YAML, TOML, XML, CSV,
/// TSV and the Excel formats.
/// </summary>
public static class OdsDataFormats {
    /// <summary>Gets the provider that reads and writes ODS.</summary>
    public static OfficeTableFormat Provider { get; } = new OdsTableFormat();

    // Cells pass through the Excel model, which the ODS conversion already maps sheet by sheet.
    private sealed class OdsTableFormat : OfficeTableFormat {
        private static readonly string[] Names = { "ods" };

        public override IReadOnlyList<string> Formats => Names;

        public override IReadOnlyList<string> ReadTableNames(Stream input, string format, CancellationToken cancellationToken) {
            long start = input.Position;
            try {
                // The ODS names, which can be longer than an Excel sheet name; OpenReader maps them to the projected sheets.
                using OdsDocument document = OdsDocument.Load(input);
                cancellationToken.ThrowIfCancellationRequested();
                return document.Sheets.Select(sheet => sheet.Name).ToArray();
            } finally {
                input.Position = start;
            }
        }

        public override DbDataReader OpenReader(Stream input, string format, OfficeTableReadRequest request, CancellationToken cancellationToken) {
            // The returned reader reads from this buffer, so it stays undisposed; a MemoryStream holds no unmanaged resources.
            var xlsx = new MemoryStream();
            string? sheetName = request.Table;
            using (OdsDocument document = OdsDocument.Load(input))
            using (ExcelDocument workbook = ToWorkbook(document, cancellationToken)) {
                if (sheetName != null) {
                    int index = document.Sheets.ToList().FindIndex(sheet => string.Equals(sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase));
                    if (index >= 0 && index < workbook.Sheets.Count) sheetName = workbook.Sheets[index].Name;
                }

                workbook.Save(xlsx);
            }

            xlsx.Position = 0;
            return ExcelDocument.OpenReader(xlsx, new ExcelReaderOptions {
                SheetName = sheetName, A1Range = request.Range, HasHeaderRow = request.HasHeaderRow, InferSchema = request.InferTypes, CancellationToken = cancellationToken
            });
        }

        // A spreadsheet past the expanded-cell limit would lose its last cells without a trace, so it is refused instead.
        private static ExcelDocument ToWorkbook(OdsDocument document, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            OdfConversionResult<ExcelDocument> result = document.ConvertToExcelWithEvidence();
            if (result.Report.ForFeature("expansion-limits").Any()) {
                result.Value.Dispose();
                throw new OfficeConversionException(
                    "The ODS spreadsheet holds more cells than the conversion expands, so its rows cannot be read in full.", result.Report);
            }

            return result.Value;
        }

        public override IReadOnlyList<OfficeDiagnostic> Write(Stream output, string format, IEnumerable<OfficeTable> tables, CancellationToken cancellationToken) {
            using var xlsx = new MemoryStream();
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            ExcelWorkbookWriter? writer = null;
            try {
                foreach (OfficeTable table in tables) {
                    writer ??= ExcelDocument.CreateWriter(xlsx, new ExcelWriterOptions { IncludeHeaderRow = table.IncludeHeaderRow, LeaveOpen = true });
                    writer.WriteTable(UniqueName(table.Name, used), table.Rows, cancellationToken);
                }

                writer ??= ExcelDocument.CreateWriter(xlsx, new ExcelWriterOptions { CreateTable = true, LeaveOpen = true });
            } finally {
                writer?.Dispose();
            }

            xlsx.Position = 0;
            using ExcelDocument workbook = ExcelDocument.Load(xlsx);
            using OdsDocument document = workbook.ToOds(null, out OfficeConversionReport report, cancellationToken);
            document.Save(output);
            return report.Diagnostics;
        }

        public override IReadOnlyList<OfficeDiagnostic>? Convert(Stream input, string source, Stream output, string target, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            input.CopyTo(output, 81920);
            return Array.Empty<OfficeDiagnostic>();
        }

        // Sheet names: at most 31 characters, none of []:*?/\, unique without regard to case.
        private static string UniqueName(string name, HashSet<string> used) {
            var builder = new System.Text.StringBuilder(name.Length);
            foreach (char c in name) builder.Append(c is '[' or ']' or ':' or '*' or '?' or '/' or '\\' ? '_' : c);
            string candidate = builder.Length == 0 ? "Data" : builder.ToString();
            if (candidate.Length > 31) candidate = candidate.Substring(0, char.IsHighSurrogate(candidate[30]) ? 30 : 31);
            string unique = candidate;
            for (int i = 2; !used.Add(unique); i++) {
                string suffix = " (" + i.ToString(System.Globalization.CultureInfo.InvariantCulture) + ")";
                int keep = Math.Min(candidate.Length, 31 - suffix.Length);
                if (keep > 0 && char.IsHighSurrogate(candidate[keep - 1])) keep--;
                unique = candidate.Substring(0, keep) + suffix;
            }

            return unique;
        }
    }
}
