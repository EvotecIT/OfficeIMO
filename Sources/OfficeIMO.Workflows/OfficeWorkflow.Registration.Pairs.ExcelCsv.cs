using OfficeIMO.Csv;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    private sealed partial class PairRoute {
        // CSV and workbooks convert through the Excel.Csv adapter: delimited values become one typed worksheet,
        // and the first worksheet's used range becomes delimited values.
        private async Task<OfficeConversionReport> ConvertExcelCsvAsync(Stream input, Stream output,
            OfficeConversionOptions options, CancellationToken token) {
            if (Id == "xlsx-csv") {
                using ExcelDocument workbook = await ExcelDocument.LoadAsync(input, OfficeConverter.ExcelInputOptions(options), token).ConfigureAwait(false);
                OfficeConversionReport source = workbook.CreateLoadReport(options.SourceName!, TimeSpan.Zero);
                if (workbook.Sheets.Count == 0)
                    throw new OfficeInvalidFileException(OfficeLimitOwners.Excel, "The workbook has no worksheets to export as CSV.");
                var export = new ExcelCsvExportOptions { LossPolicy = options.LossPolicy, Culture = options.Culture };
                if (workbook.Sheets.Count > 1) source = source.WithAddedDiagnostics(new[] {
                    new OfficeDiagnostic("EXCEL_CSV_SHEETS_OMITTED", OfficeDiagnosticSeverity.Warning,
                        $"CSV holds one table, so only the first of {workbook.Sheets.Count} worksheets was exported.",
                        workbook.Sheets[0].Name, "Excel.Csv", OfficeConversionLossKind.Omission)
                });
                return await RetainSourceAsync(source,
                    () => workbook.Sheets[0].SaveAsCsvAsync(output, export, token), options.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
            }
            bool tabSeparated = string.Equals(Path.GetExtension(options.SourceName), ".tsv", StringComparison.OrdinalIgnoreCase);
            CsvLoadOptions reading = CsvProfiles.CreateLoadOptions(tabSeparated ? CsvProfile.Tsv : CsvProfile.Spreadsheet);
            if (options.Culture != null) reading.Culture = options.Culture;
            using CsvDocument csv = await CsvDocument.LoadAsync(input, reading, cancellationToken: token).ConfigureAwait(false);
            return await SaveModelAsync(await csv.ToExcelAsync(new CsvExcelExportOptions { LossPolicy = options.LossPolicy }, token).ConfigureAwait(false),
                model => model.SaveAsync(output, null, token), token).ConfigureAwait(false);
        }
    }
}
