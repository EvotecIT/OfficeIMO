using System.Data.Common;
using System.IO.Compression;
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
            // The conversion applies its own loss policy to the findings.
            return workbook.Save(output, new ExcelSaveOptions { Format = target, LossPolicy = OfficeLossPolicy.Report }, cancellationToken).Diagnostics;
        }

        public override IReadOnlyList<OfficeDiagnostic>? Convert(Stream input, string source, Stream output, string target, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            bool sameFormat = string.Equals(source, target, StringComparison.OrdinalIgnoreCase);
            // XLSM, XLTX, XLTM and XLAM read as XLSX, but a copy would keep their template or macro package type.
            bool normalize = sameFormat && Parse(source) == ExcelFileFormat.Xlsx && IsMacroOrTemplatePackage(input);
            if (sameFormat && !normalize) {
                input.CopyTo(output, 81920);
                return Array.Empty<OfficeDiagnostic>();
            }

            using ExcelDocument workbook = ExcelDocument.Load(input, new ExcelLoadOptions(), out OfficeConversionReport loaded);
            cancellationToken.ThrowIfCancellationRequested();
            if (!normalize) {
                OfficeConversionReport saved = workbook.Save(output, new ExcelSaveOptions { Format = Parse(target), LossPolicy = OfficeLossPolicy.Report }, cancellationToken);
                return loaded.Diagnostics.Concat(saved.Diagnostics).ToList();
            }

            if (!workbook.HasVbaProject) {
                SaveAsWorkbook(workbook, output);
                return loaded.Diagnostics;
            }

            // Like Excel's Save As .xlsx, the VBA project is dropped and reported rather than refusing the conversion.
            workbook.RemoveVbaProject();
            SaveAsWorkbook(workbook, output);
            return new List<OfficeDiagnostic>(loaded.Diagnostics) {
                new OfficeDiagnostic("excel-vba-project-removed", OfficeDiagnosticSeverity.Warning,
                    "The source contains VBA, but .xlsx cannot carry a VBA project; the macros were removed.",
                    location: "xl/vbaProject.bin", format: source + " to " + target, lossKind: OfficeConversionLossKind.Omission)
            };
        }

        private static bool IsMacroOrTemplatePackage(Stream input) {
            long start = input.Position;
            try {
                using var archive = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
                ZipArchiveEntry? types = archive.Entries.FirstOrDefault(entry => string.Equals(entry.FullName, "[Content_Types].xml", StringComparison.OrdinalIgnoreCase));
                if (types == null || types.Length > 1024 * 1024) return false;
                using var reader = new StreamReader(types.Open());
                string text = reader.ReadToEnd();
                return text.IndexOf("spreadsheetml.template.main+xml", StringComparison.OrdinalIgnoreCase) >= 0
                    || text.IndexOf("application/vnd.ms-excel.sheet.macroEnabled.main+xml", StringComparison.OrdinalIgnoreCase) >= 0
                    || text.IndexOf("application/vnd.ms-excel.template.macroEnabled.main+xml", StringComparison.OrdinalIgnoreCase) >= 0
                    || text.IndexOf("application/vnd.ms-excel.addin.macroEnabled.main+xml", StringComparison.OrdinalIgnoreCase) >= 0;
            } catch (InvalidDataException) {
                return false;
            } finally {
                input.Position = start;
            }
        }

        // A save to an .xlsx path sets the plain workbook type, and refuses a workbook that still holds VBA.
        private static void SaveAsWorkbook(ExcelDocument workbook, Stream output) {
            string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            try {
                string path = Path.Combine(directory, "workbook.xlsx");
                workbook.Save(path);
                using var saved = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                saved.CopyTo(output, 81920);
            } finally {
                Directory.Delete(directory, recursive: true);
            }
        }

        private static void WriteXlsx(Stream output, IEnumerable<OfficeTable> tables, CancellationToken cancellationToken) {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            ExcelWorkbookWriter? writer = null;
            try {
                foreach (OfficeTable table in tables) {
                    writer ??= ExcelDocument.CreateWriter(output, new ExcelWriterOptions { CreateTable = false, LeaveOpen = true });
                    // Structured data reports what a cell cannot hold through its conversion context.
                    DbDataReader cells = table.Rows is StructuredDataReader rows ? new ExcelValueReader(rows) : table.Rows;
                    writer.WriteReaderTable(ExcelDataConversions.SheetName(table.Name, used), cells, table.IncludeHeaderRow, cancellationToken);
                }

                writer ??= ExcelDocument.CreateWriter(output, new ExcelWriterOptions { CreateTable = false, LeaveOpen = true });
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
