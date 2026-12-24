using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Csv;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public class ExcelCsvExtensionsTests {
    [Theory]
    [InlineData(null, "1234.5", "03/05/2026 00:00:00")]
    [InlineData("de-DE", "1234,5", "05.03.2026 00:00:00")]
    public void NumberAndDateHeadersFollowTheExportCultureAndNotTheMachine(string? culture, string number, string date) {
        CultureInfo machine = CultureInfo.CurrentCulture;
        try {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("fi-FI");
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Values");
            sheet.Cell(1, 1).Value(1234.5);
            sheet.Cell(1, 2).Value(new DateTime(2026, 3, 5));
            sheet.Cell(2, 1).Value(2.5);
            using var output = new MemoryStream();
            sheet.SaveAsCsv(output, new ExcelCsvExportOptions {
                Culture = culture == null ? null : CultureInfo.GetCultureInfo(culture), CsvSave = new CsvSaveOptions { Delimiter = ';' }
            });
            Assert.StartsWith(number + ";" + date, Encoding.UTF8.GetString(output.ToArray()).TrimStart('\uFEFF'));
            Assert.Equal(new[] { "1234.5", "03/05/2026 00:00:00" }, sheet.ToDataTable().Columns.Cast<System.Data.DataColumn>().Select(column => column.ColumnName));
        } finally {
            CultureInfo.CurrentCulture = machine;
        }
    }

    [Theory]
    [InlineData(null)]
    [InlineData(1)]
    [InlineData(3)]
    public void ColumnFormatPlansFindNumberAndDateHeadersByTheirCultureNames(int? headerRow) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Values");
        int row = headerRow ?? 1;
        if (row > 1) sheet.Cell(1, 1).Value("Title");
        sheet.Cell(row, 1).Value(1234.5);
        sheet.Cell(row, 2).Value(new DateTime(2026, 3, 5));
        sheet.Cell(row, 3).Value("Amount");
        for (int column = 1; column <= 3; column++) sheet.Cell(row + 1, column).Value(2.5);

        ExcelColumnFormatPlan plan = new ExcelColumnFormatPlan().AddFormat("1234,5", "0.00").AddFormat("05.03.2026 00:00:00", "0.00").AddFormat("Amount", "0.00");
        IReadOnlyList<ExcelColumnFormatResult> results = sheet.ApplyColumnFormatPlan(plan, headerRow: headerRow,
            options: new ExcelReaderOptions { Culture = CultureInfo.GetCultureInfo("de-DE") });

        Assert.Equal(new int?[] { 1, 2, 3 }, results.Select(result => result.ColumnIndex));
    }

    [Fact]
    public void ColumnFormatPlansAlsoFindHeadersByTheirStoredTextAndReportRowsOutsideTheSheet() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Values");
        sheet.Cell(1, 1).Value("Title");
        sheet.Cell(3, 1).Value(true);
        sheet.Cell(3, 2).Value(false);
        sheet.Cell(3, 3).Value(new DateTime(2026, 3, 5));
        sheet.Cell(4, 1).Value(2.5);

        ExcelColumnFormatPlan plan = new ExcelColumnFormatPlan().AddFormat("1", "0.00").AddFormat("True", "0.00").AddFormat("0", "0.00").AddFormat("46086", "0.00");
        Assert.Equal(new int?[] { 1, 1, 2, 3 }, sheet.ApplyColumnFormatPlan(plan, headerRow: 3).Select(result => result.ColumnIndex));
        Assert.All(sheet.ApplyColumnFormatPlan(plan, headerRow: 1_048_577), result => Assert.False(result.Applied));
    }

    [Fact]
    public void TsvFilesConvertToWorkbooksWithQuotesAsData() {
        string directory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string source = Path.Combine(directory, "notes.tsv");
            File.WriteAllText(source, "Id\tNote\n1\t\"open\n2\tsays \"hi\", twice\n");
            using var imported = ExcelDocument.Create();
            imported.ImportCsv(source);
            using ExcelDocument converted = CsvDocument.Load(source).ToExcel();
            foreach (ExcelSheet sheet in new[] { imported["Import"], converted["Import"] }) {
                Assert.True(sheet.TryGetCellText(2, 2, out string? first));
                Assert.Equal("\"open", first);
                Assert.True(sheet.TryGetCellText(3, 2, out string? second));
                Assert.Equal("says \"hi\", twice", second);
            }

            string exported = Path.Combine(directory, "export.tsv");
            var export = new ExcelCsvExportOptions();
            export.Validate();
            imported["Import"].SaveAsCsv(exported, export);
            byte[] baseline = File.ReadAllBytes(exported);
            Assert.Same(export.CsvSave, export.CsvSave);
            export.Validate();
            imported["Import"].SaveAsCsv(exported, export);
            Assert.Equal(baseline, File.ReadAllBytes(exported));
            var customized = export.Clone();
            customized.CsvSave.Delimiter = ';';
            using var separated = new MemoryStream();
            imported["Import"].SaveAsCsv(separated, customized);
            Assert.StartsWith("Id;Note", Encoding.UTF8.GetString(separated.ToArray()));
            var windows = export.Clone();
            windows.CsvSave.NewLine = "\r\n";
            imported["Import"].SaveAsCsv(exported, windows);
            Assert.StartsWith("Id\tNote\r\n", File.ReadAllText(exported));
            imported["Import"].SaveAsCsv(exported, export.Clone());
            Assert.Equal("Id\tNote\n1\t\"open\n2\tsays \"hi\", twice\n", File.ReadAllText(exported));
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CanonicalConversionsRetainValuesReportsAndCsvSavePolicies(bool asynchronous) {
        using var workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(2, 1).Value("Alpha");
        var options = new ExcelCsvExportOptions { Range = "A1:A2" };
        OfficeConversionResult<CsvDocument> converted = await sheet.ToCsvAsync(options);
        Assert.Equal("Alpha", Assert.Single(converted.Value.AsEnumerable())[0]);
        Assert.Null(converted.Report.OutputPath);
        Assert.Contains(converted.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Unassessed);
        OfficeConversionResult<ExcelDocument> restored = await converted.Value.ToExcelAsync(new CsvExcelExportOptions { CsvLoad = new CsvLoadOptions { InferSchema = false } });
        using (restored.Value) {
            Assert.False(restored.Report.HasLoss);
            Assert.True(restored.Value["Import"].TryGetCellText(2, 1, out string? value));
            Assert.Equal("Alpha", value);
        }
        using var output = new MemoryStream();
        OfficeConversionException loss = await Assert.ThrowsAsync<OfficeConversionException>(() =>
            sheet.SaveAsCsvAsync(output, new ExcelCsvExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.True(loss.Report.HasLoss);
        Assert.Equal(0, output.Length);
        Assert.True(output.CanWrite);

        string directory = Path.Combine(Path.GetTempPath(), "officeimo-csv-save-report-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string csvPath = Path.Combine(directory, "output.csv");
            string csvDestination = Path.Combine(directory, ".", "output.csv");
            OfficeConversionReport csvReport = asynchronous
                ? await sheet.SaveAsCsvAsync(csvDestination, options)
                : sheet.SaveAsCsv(csvDestination, options);
            Assert.Equal(Path.GetFullPath(csvPath), csvReport.OutputPath);
            Assert.Contains(csvReport.Diagnostics, diagnostic => diagnostic.Code == "EXCEL_CSV_VALUES_ONLY"
                && diagnostic.LossKind == OfficeConversionLossKind.Unassessed);
            Assert.Equal("Alpha", Assert.Single(CsvDocument.Load(csvPath).AsEnumerable())[0]);
            using var csvStream = new MemoryStream();
            OfficeConversionReport csvStreamReport = asynchronous
                ? await sheet.SaveAsCsvAsync(csvStream, options)
                : sheet.SaveAsCsv(csvStream, options);
            Assert.Null(csvStreamReport.OutputPath);
            Assert.True(csvStream.CanWrite);
            Assert.Equal(csvReport.Diagnostics.Select(diagnostic => (diagnostic.Code, diagnostic.LossKind)),
                csvStreamReport.Diagnostics.Select(diagnostic => (diagnostic.Code, diagnostic.LossKind)));
            csvStream.Position = 0;
            Assert.Equal("Alpha", Assert.Single(CsvDocument.Load(csvStream).AsEnumerable())[0]);

            var excelOptions = new CsvExcelExportOptions { CsvLoad = new CsvLoadOptions { InferSchema = false } };
            string excelPath = Path.Combine(directory, "output.xlsx");
            OfficeConversionReport excelReport = asynchronous
                ? await converted.Value.SaveAsExcelAsync(Path.Combine(directory, ".", "output.xlsx"), excelOptions)
                : converted.Value.SaveAsExcel(Path.Combine(directory, ".", "output.xlsx"), excelOptions);
            Assert.Equal(Path.GetFullPath(excelPath), excelReport.OutputPath);
            Assert.False(excelReport.HasLoss);
            using ExcelDocument saved = ExcelDocument.Load(excelPath);
            Assert.True(saved["Import"].TryGetCellText(2, 1, out string? savedValue));
            Assert.Equal("Alpha", savedValue);
            using var excelStream = new MemoryStream();
            OfficeConversionReport excelStreamReport = asynchronous
                ? await converted.Value.SaveAsExcelAsync(excelStream, excelOptions)
                : converted.Value.SaveAsExcel(excelStream, excelOptions);
            Assert.Null(excelStreamReport.OutputPath);
            Assert.True(excelStream.CanWrite);
            Assert.False(excelStreamReport.HasLoss);
            excelStream.Position = 0;
            using ExcelDocument streamed = ExcelDocument.Load(excelStream);
            Assert.True(streamed["Import"].TryGetCellText(2, 1, out string? streamedValue));
            Assert.Equal("Alpha", streamedValue);
        } finally {
            Directory.Delete(directory, recursive: true);
        }

        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".csv");
        File.WriteAllText(path, "retained");
        try {
            OfficeConversionException conflict = Assert.Throws<OfficeConversionException>(() =>
                sheet.SaveAsCsv(path, new ExcelCsvExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
            Assert.IsAssignableFrom<IOException>(conflict.InnerException);
            Assert.Contains(conflict.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
            Assert.Equal("retained", File.ReadAllText(path));
        } finally { File.Delete(path); }
    }

    [Fact]
    public void CsvImportChecksMethodCancellationBeforeCreatingReaders() {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        var loadOptions = new CsvLoadOptions();
        var options = new CsvExcelExportOptions { CsvLoad = loadOptions };
        CsvDocument csv = CsvDocument.Parse("Name\r\nAlpha");
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);
        ExcelSheet sheet = document.AddSheet("Existing");

        Assert.Throws<OperationCanceledException>(() =>
            document.ImportCsv(csv, options, cancellation.Token));
        Assert.Throws<OperationCanceledException>(() =>
            sheet.ImportCsv(Utf8Csv("Name\r\nAlpha"), options, cancellation.Token));

        Assert.Single(document.Sheets);
    }

    [Fact]
    public void EmptyCsvImportReturnsAnEmptyRange() {
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);

        ExcelCsvReport result = document.ImportCsv(
            Utf8Csv(string.Empty),
            new CsvExcelExportOptions { SheetName = "Empty" });

        Assert.Equal("Empty", result.SheetName);
        Assert.Null(result.TableName);
        Assert.Equal(string.Empty, result.Range);
        Assert.Equal("A1:A1", document["Empty"].UsedRange.Address);
    }

    [Fact]
    public void SkippedCsvRecordsAreReportedAsOmissions() {
        using var document = ExcelDocument.Create(new MemoryStream());
        var options = new CsvExcelExportOptions { SheetName = "Data" };
        options.CsvLoad.QuoteParsingMode = CsvQuoteParsingMode.Strict;
        options.CsvLoad.ParseErrorAction = CsvParseErrorAction.SkipRow;

        ExcelCsvReport skipped = document.ImportCsv(Utf8Csv("Name,Value\nAlpha,1\nBroken,\"one\"two\nBeta,2\n"), options);
        ExcelCsvReport clean = document.ImportCsv(Utf8Csv("Name,Value\nAlpha,1\n"), new CsvExcelExportOptions { SheetName = "Clean" });

        Assert.Equal(2, skipped.ItemsWritten);
        Assert.True(skipped.HasLoss);
        Assert.Single(skipped.Diagnostics, diagnostic => diagnostic.Code == "CSV_EXCEL_RECORD_SKIPPED");
        using var parsed = CsvDocument.Parse("Name,Value\nAlpha,1\nBroken,\"one\"two\nBeta,2\n", options.CsvLoad);
        Assert.Single(parsed.ParseErrors);
        options.SheetName = "Parsed";
        ExcelCsvReport loaded = document.ImportCsv(parsed, options);
        Assert.Equal(skipped.ItemsWritten, loaded.ItemsWritten);
        Assert.Single(loaded.Diagnostics, diagnostic => diagnostic.Code == "CSV_EXCEL_RECORD_SKIPPED");
        ExcelCsvReport inserted = document.AddSheet("Sheet").ImportCsv(parsed, options);
        Assert.Single(inserted.Diagnostics, diagnostic => diagnostic.Code == "CSV_EXCEL_RECORD_SKIPPED");
        Assert.DoesNotContain(clean.Diagnostics, diagnostic => diagnostic.Code == "CSV_EXCEL_RECORD_SKIPPED");
    }

    [Fact]
    public void CsvStreamImportReportsTheEffectiveDelimiterTextCharacter() {
        var options = new CsvExcelExportOptions {
            SheetName = "Imported",
            CsvLoad = new CsvLoadOptions { DelimiterText = "||", InferSchema = false }
        };
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);

        ExcelCsvReport result = document.ImportCsv(Utf8Csv("Name||Value\r\nAlpha||1"), options);

        Assert.Equal("||", result.DelimiterText);
        Assert.True(document["Imported"].TryGetCellText(2, 2, out string? value));
        Assert.Equal("1", value);
    }

    [Fact]
    public void CsvDocumentImportReportsFallbackForEmptyDelimiterText() {
        var csv = CsvDocument.Parse("Name,Value\nAlpha,1\n", new CsvLoadOptions { DelimiterText = "" });
        using var document = ExcelDocument.Create();
        ExcelCsvReport result = document.ImportCsv(csv);
        Assert.Equal(",", result.DelimiterText);
        Assert.Equal(",", result.DelimiterText);
    }

    [Fact]
    public void CsvStreamImportEnforcesMaxInputBytesBeforeCreatingOrMutatingSheets() {
        var options = new CsvExcelExportOptions {
            SheetName = "Rejected",
            CsvLoad = new CsvLoadOptions { MaxInputBytes = 8 }
        };
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);
        ExcelSheet existing = document.AddSheet("Existing");

        Assert.Throws<OfficeLimitExceededException>(() =>
            document.ImportCsv(Utf8Csv("Name\r\nAlpha"), options));
        Assert.Throws<OfficeLimitExceededException>(() =>
            existing.ImportCsv(Utf8Csv("Name\r\nAlpha"), options));

        Assert.DoesNotContain(document.Sheets, sheet => sheet.Name == "Rejected");
        Assert.Equal("A1:A1", existing.UsedRange.Address);
    }

    [Fact]
    public void WorksheetCsvExportHonorsReadOptionsCancellationBeforeWriting() {
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(2, 1).Value("Alpha");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        var readOptions = new ExcelReaderOptions { CancellationToken = cancellation.Token };
        using var destination = new MemoryStream();

        Assert.ThrowsAny<OperationCanceledException>(() =>
            sheet.SaveAsCsv(destination, new ExcelCsvExportOptions { ExcelReader = readOptions }));
        Assert.Equal(0, destination.Length);
    }

    [Fact]
    public void WorksheetCsvRoundTripPreservesQuotedAndMultilineFields() {
        const string csv = "Name,Note,Amount\r\nAlpha,\"Hello, \"\"world\"\"\",10.5\r\nBeta,\"Line\r\nbreak\",20\r\n";
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);
        ExcelSheet sheet = document.AddSheet("Data");

        ExcelCsvReport imported = sheet.ImportCsv(Utf8Csv(csv), new CsvExcelExportOptions {
            CsvLoad = new CsvLoadOptions { InferSchema = false }
        });
        using DataTable table = sheet.ToDataTable("A1:C3");
        string exported = sheet.ToCsv(new ExcelCsvExportOptions { Range = "A1:C3" }).ToString();

        Assert.Equal("A1:C3", imported.Range);
        Assert.Equal("Hello, \"world\"", table.Rows[0]["Note"]);
        Assert.Equal("Line\r\nbreak", table.Rows[1]["Note"]);
        Assert.Contains("\"Hello, \"\"world\"\"\"", exported);
        Assert.Contains("\"Line\r\nbreak\"", exported);
    }

    [Fact]
    public void WorksheetCsvExportPreservesFirstDataRowWhenThereIsNoHeader() {
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Alpha");
        sheet.Cell(1, 2).Value(10);
        sheet.Cell(2, 1).Value("Beta");
        sheet.Cell(2, 2).Value(20);
        var saveOptions = new CsvSaveOptions { IncludeHeaderRow = true, NewLine = "\n" };

        string exported = sheet.ToCsv(new ExcelCsvExportOptions { Range = "A1:B2", HasHeaderRow = false }).ToCsv(new CsvSaveOptions { IncludeHeaderRow = false, NewLine = saveOptions.NewLine });
        CsvDocument csv = sheet.ToCsv(new ExcelCsvExportOptions { Range = "A1:B2", HasHeaderRow = false });
        CsvRow[] rows = csv.AsEnumerable().ToArray();

        Assert.Equal("Alpha,10\nBeta,20\n", exported);
        Assert.True(saveOptions.IncludeHeaderRow);
        Assert.Equal(2, rows.Length);
        Assert.Equal("Alpha", rows[0][0]);
        Assert.Equal("Beta", rows[1][0]);
    }

    [Fact]
    public void WorksheetCsvImportUsesCanonicalMismatchPolicy() {
        const string csv = "Name,Value\r\nAlpha,1,Extra\r\nBeta,\r\n";
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);
        ExcelSheet sheet = document.AddSheet("Data");

        ExcelCsvReport imported = sheet.ImportCsv(Utf8Csv(csv), new CsvExcelExportOptions {
            CsvLoad = new CsvLoadOptions { InferSchema = false }
        });
        using DataTable table = sheet.ToDataTable("A1:B3");

        Assert.Equal("A1:B3", imported.Range);
        Assert.Equal(new[] { "Name", "Value" }, table.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
        Assert.Equal(string.Empty, table.Rows[1]["Value"]);
    }

    [Fact]
    public void DelimitedImportDetectsDelimiterAndCreatesRequestedTable() {
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);

        ExcelCsvReport result = document.ImportCsv(
            Utf8Csv("Name;Amount\r\nAlpha;10.5\r\nBeta;11.75"),
            new CsvExcelExportOptions {
                CsvLoad = new CsvLoadOptions {
                    DetectDelimiter = true,
                    Culture = CultureInfo.InvariantCulture
                },
                SheetName = "Import",
                TableName = "ImportData"
            });

        Assert.Equal("Import", result.SheetName);
        Assert.Equal("ImportData", result.TableName);
        Assert.Equal("A1:B3", result.Range);
        Assert.Equal(";", result.DelimiterText);
        document.Save();
        stream.Position = 0;
        using ExcelDocument reloaded = ExcelDocument.Load(
            stream,
            new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
        Assert.Equal("ImportData", reloaded.GetTables().Single().Name);
    }

    [Fact]
    public void CsvImportReportsSanitizedAndUniqueTableNames() {
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);

        ExcelCsvReport sanitized = document.ImportCsv(
            Utf8Csv("Name,Amount\r\nAlpha,10.5"),
            new CsvExcelExportOptions {
                SheetName = "Sales Data"
            });
        ExcelCsvReport unique = document.ImportCsv(
            Utf8Csv("Name,Amount\r\nBeta,11.5"),
            new CsvExcelExportOptions {
                SheetName = "Second",
                TableName = "Sales Data"
            });

        Assert.Equal("Sales_Data", sanitized.TableName);
        Assert.Equal("Sales_Data2", unique.TableName);
        Assert.Equal(sanitized.TableName, document.GetTables().Single(table => table.SheetName == "Sales Data").Name);
        Assert.Equal(unique.TableName, document.GetTables().Single(table => table.SheetName == "Second").Name);
    }

    [Fact]
    public void CsvImportDefaultsTableNameToTheEffectiveWorksheetName() {
        using var stream = new MemoryStream();
        using (var document = ExcelDocument.Create(stream)) {
            document.ImportCsv(
                Utf8Csv("Name,Amount\r\nAlpha,10.5"),
                new CsvExcelExportOptions { SheetName = "Orders" });
            document.Save();
        }

        stream.Position = 0;
        using ExcelDocument reloaded = ExcelDocument.Load(
            stream,
            new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
        ExcelTableInfo table = Assert.Single(reloaded.GetTables());
        Assert.Equal("Orders", table.Name);
        Assert.Equal("Orders", table.SheetName);
    }

    [Fact]
    public void DelimitedImportSkipsLogicalRecordsBeforeDetection() {
        using var stream = new MemoryStream();
        using var document = ExcelDocument.Create(stream);

        ExcelCsvReport result = document.ImportCsv(
            Utf8Csv("\"generated\r\nstill,has,commas\"\r\nName;Amount\r\nAlpha;10.5"),
            new CsvExcelExportOptions {
                SheetName = "Import",
                CsvLoad = new CsvLoadOptions {
                    DetectDelimiter = true,
                    SkipInitialRecords = 1
                }
            });

        Assert.Equal("A1:B2", result.Range);
        Assert.Equal(";", result.DelimiterText);
        Assert.True(document["Import"].TryGetCellText(2, 2, out string? amount));
        Assert.Equal("10.5", amount);
    }

    [Fact]
    public void CsvFileImportUsesCanonicalHeaderWidth() {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Reader.Csv." + Guid.NewGuid().ToString("N") + ".csv");
        try {
            File.WriteAllText(path, "Name\r\nAlpha,10.5\r\nBeta,11.75");
            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(stream);

            ExcelCsvReport result = document.ImportCsv(path, new CsvExcelExportOptions {
                SheetName = "Import"
            });

            Assert.Equal("A1:A3", result.Range);
            Assert.True(document["Import"].TryGetCellText(2, 1, out string? name));
            Assert.Equal("Alpha", name);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void DelimitedCompressedFileImportDetectsDelimiterAndReadsRows() {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Reader.Csv." + Guid.NewGuid().ToString("N") + ".csv.gz");
        try {
            CsvDocument.Create()
                .Headers("Name", "Amount")
                .AddRow("Alpha", 10.5m)
                .AddRow("Beta", 11.75m)
                .Save(path, new CsvSaveOptions {
                    Delimiter = ';',
                    CompressionType = CsvCompressionType.GZip
                });

            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(stream);

            ExcelCsvReport result = document.ImportCsv(path, new CsvExcelExportOptions {
                SheetName = "Import",
                CsvLoad = new CsvLoadOptions {
                    DetectDelimiter = true,
                    Culture = CultureInfo.InvariantCulture
                }
            });

            Assert.Equal("A1:B3", result.Range);
            Assert.Equal(";", result.DelimiterText);
            Assert.True(document["Import"].TryGetCellText(2, 2, out string? amount));
            Assert.Equal("10.5", amount);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    private static MemoryStream Utf8Csv(string text) => new(Encoding.UTF8.GetBytes(text));
}
