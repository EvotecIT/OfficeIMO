using System.Data;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Excel;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class ScopedReportTests {
    [Theory]
    [InlineData("2008")]
    [InlineData("2010")]
    [InlineData("2016")]
    public void NestedTablixUsesItsEnclosingGroupAndDatasetTotals(string version) {
        string fixture = GetFixture();
        if (version == "2008") {
            fixture = fixture.Replace("<ReportSections>", "").Replace("<ReportSection>", "")
                .Replace("</ReportSection>", "").Replace("</ReportSections>", "");
        }
        fixture = fixture.Replace("/reporting/2016/", $"/reporting/{version}/");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        ReportDefinition template = RdlReport.Load(source);
        Assert.True(source.CanRead);
        Assert.Equal($"RDL-{version}", template.Profile);
        ReportResult result = template.Compile(ReportOutputs.Pdf).Prepare(CreateBindings()).Run();

        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        output.Position = 0;
        using var document = PdfDocument.Load(output);

        Assert.Equal(1, result.PageCount);
        string text = Regex.Replace(document.ExtractText(), @"\s+", " ").Trim();
        Assert.Equal("Regional sales North 37.5 South 7.5 Grand total 45.0", text);
    }

    [Fact]
    public void DefinitionExchangePreservesNestedScopesAndInputColumnMapping() {
        string fixture = GetFixture().Replace("<DataField>Amount</DataField>", "<DataField>SalesAmount</DataField>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        string json = RdlReport.WriteExchange(RdlReport.Load(source));
        var report = RdlReport.ReadExchange(json);
        var options = CreateBindings();
        options.Data["Sales"].Columns["Amount"]!.ColumnName = "SalesAmount";

        var result = report.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        output.Position = 0;
        using var document = PdfDocument.Load(output);

        Assert.Equal(1, result.PageCount);
        Assert.Equal("Regional sales North 37.5 South 7.5 Grand total 45.0",
            Regex.Replace(document.ExtractText(), @"\s+", " ").Trim());
    }

    [Fact]
    public void PreparedXlsxKeepsTypedRowsWhenTheSourceTableChanges() {
        var options = CreateBindings();
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var prepared = RdlReport.Load(source).Compile(ReportOutputs.TabularXlsx).Prepare(options);
        options.Data["Sales"].Rows[0]["Amount"] = 900m;

        ReportResult result = prepared.Run();
        using var output = new MemoryStream();
        result.SaveAsTabularXlsx(output);
        output.Position = 0;
        using var workbook = ExcelDocument.Load(output);
        var sheet = workbook.GetSheet("Sales");

        Assert.Equal(new[] { "North", "South", "North" }, Enumerable.Range(2, 3).Select(row => sheet.Cell(row, 1).GetValue<string>()).ToArray());
        Assert.Equal(new[] { 10m, 7.5m, 27.5m }, Enumerable.Range(2, 3).Select(row => sheet.Cell(row, 2).GetValue<decimal>()).ToArray());
        Assert.Equal(0, result.PageCount);
    }

    [Fact]
    public void OnePreparedResultReplacesBothReportFilesWithCompleteOutputs() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var result = RdlReport.Load(source).Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(CreateBindings()).Run();
        using var directory = new DestinationDirectory();
        string pdfPath = Path.Combine(directory.Path, "sales.pdf");
        string xlsxPath = Path.Combine(directory.Path, "sales.xlsx");
        File.WriteAllText(pdfPath, "Previous PDF");
        File.WriteAllText(xlsxPath, "Previous workbook");

        result.SaveAsPdf(pdfPath);
        result.SaveAsTabularXlsx(xlsxPath);

        using var pdf = PdfDocument.Load(pdfPath);
        using var workbook = ExcelDocument.Load(xlsxPath);
        Assert.Equal(1, result.PageCount);
        Assert.Equal("Regional sales North 37.5 South 7.5 Grand total 45.0",
            Regex.Replace(pdf.ExtractText(), @"\s+", " ").Trim());
        Assert.Equal(27.5m, workbook.GetSheet("Sales").Cell("B4").GetValue<decimal>());
        Assert.Equal(new[] { pdfPath, xlsxPath }, Directory.GetFileSystemEntries(directory.Path).OrderBy(path => path, StringComparer.Ordinal));
    }

    [Fact]
    public void StrictPdfClippingPreservesTheExistingFile() {
        string fixture = GetFixture().Replace("<Top>0in</Top><Left>0in</Left><Height>0.25in</Height>",
            "<Top>0in</Top><Left>0in</Left><Height>1pt</Height>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var result = RdlReport.Load(source).Compile(ReportOutputs.Pdf).Prepare(CreateBindings()).Run();
        using var directory = new DestinationDirectory();
        string path = Path.Combine(directory.Path, "sales.pdf");
        byte[] existing = { 12, 34, 56, 78 };
        File.WriteAllBytes(path, existing);

        var error = Assert.Throws<ReportException>(() => result.SaveAsPdf(path));

        Assert.Equal("REPORT_PDF_LAYOUT", error.Code);
        Assert.Equal(existing, File.ReadAllBytes(path));
        Assert.Equal(path, Assert.Single(Directory.GetFileSystemEntries(directory.Path)));
    }

    [Fact]
    public void UnsupportedPrintBehaviorIsDiagnosedDuringCompile() {
        string unsupported = GetFixture().Replace("<Textbox Name=\"Heading\">", "<Textbox Name=\"Heading\"><CanGrow>1</CanGrow>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(unsupported));
        ReportDefinition report = RdlReport.Load(source);

        ReportException failure = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf));
        Assert.Equal("RDL_UNSUPPORTED", failure.Code);
        Assert.StartsWith("Textbox", failure.Location);
    }

    [Fact]
    public void MissingBoundColumnIsDiagnosedDuringPreparation() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var plan = RdlReport.Load(source).Compile(ReportOutputs.Pdf);
        var options = CreateBindings();
        options.Data["Sales"].Columns["Amount"]!.ColumnName = "Other";

        ReportException failure = Assert.Throws<ReportException>(() => plan.Prepare(options));
        Assert.Equal("REPORT_BINDING_COLUMN", failure.Code);
        Assert.Equal("Sales", failure.Location);
        Assert.Contains("Amount", failure.Message);
    }

    [Fact]
    public void TabularExportDoesNotRequirePrintOnlyFeatures() {
        string fixture = GetFixture().Replace("<Textbox Name=\"Heading\">", "<Textbox Name=\"Heading\"><CanGrow>1</CanGrow>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        ReportDefinition template = RdlReport.Load(source);
        var result = template.Compile(ReportOutputs.TabularXlsx).Prepare(CreateBindings()).Run();
        using var output = new MemoryStream();
        result.SaveAsTabularXlsx(output);
        output.Position = 0;
        using var workbook = ExcelDocument.Load(output);

        Assert.Equal(27.5m, workbook.GetSheet("Sales").Cell("B4").GetValue<decimal>());
        Assert.Equal(0, result.PageCount);
    }

    [Fact]
    public void AnAggregateCannotReadAnUndeclaredFieldEvenWithoutData() {
        string fixture = GetFixture().Replace("Sum(Fields!Amount.Value, \"Sales\")", "Sum(Fields!Missing.Value, \"Sales\")");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var error = Assert.Throws<ReportException>(() => RdlReport.Load(source));
        Assert.Equal("RDL_FIELD_UNKNOWN", error.Code);
        Assert.Contains("Missing", error.Message);
    }

    [Fact]
    public void ADeclaredBodyWidthCannotOverflowThePageSilently() {
        string fixture = GetFixture().Replace("<Width>6in</Width>", "<Width>9in</Width>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var error = Assert.Throws<ReportException>(() => RdlReport.Load(source));
        Assert.Equal("RDL_PAGE_GEOMETRY", error.Code);
    }

    [Fact]
    public void PreparationRejectsDataThatWouldExceedTheCellLimit() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var plan = RdlReport.Load(source).Compile(ReportOutputs.TabularXlsx);
        var options = CreateBindings();
        options.MaxDataCells = 5;

        var error = Assert.Throws<ReportException>(() => plan.Prepare(options));
        Assert.Equal("REPORT_CELL_LIMIT", error.Code);
    }

    [Fact]
    public void TabularExportKeepsTrailingBlankRows() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var plan = RdlReport.Load(source).Compile(ReportOutputs.TabularXlsx);
        var options = CreateBindings();
        options.Data["Sales"].Rows.Add(DBNull.Value, DBNull.Value);
        options.Data["Sales"].Rows.Add(DBNull.Value, DBNull.Value);

        using var output = new MemoryStream();
        plan.Prepare(options).Run().SaveAsTabularXlsx(output);
        output.Position = 0;
        using var workbook = ExcelDocument.Load(output);
        Assert.Equal("A1:B6", workbook.GetSheet("Sales").GetTableRange("Sales"));
    }

    [Fact]
    public void TabularExportRejectsWideNumbersBeforeWriting() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var plan = RdlReport.Load(source).Compile(ReportOutputs.TabularXlsx);
        var options = CreateBindings();
        options.Data["Sales"].Rows[0]["Amount"] = 1234567890123456m;
        using var output = new MemoryStream();

        var error = Assert.Throws<ReportException>(() => plan.Prepare(options).Run().SaveAsTabularXlsx(output));
        Assert.Equal("REPORT_XLSX_NUMBER", error.Code);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void GroupingAndPaginationShareTheSameWorkLimit() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var plan = RdlReport.Load(source).Compile(ReportOutputs.Pdf);
        var options = CreateBindings();
        options.MaxWork = 3;

        var error = Assert.Throws<ReportException>(() => plan.Prepare(options).Run());
        Assert.Equal("REPORT_WORK_LIMIT", error.Code);
    }

    [Fact]
    public void TextRunsAreBoundedBeforeTheirValuesAreConcatenated() {
        string longText = new string('A', 600);
        string fixture = GetFixture().Replace("<Value>Regional sales</Value>",
            $"<Value>{longText}</Value></TextRun><TextRun><Value>{longText}</Value>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var plan = RdlReport.Load(source).Compile(ReportOutputs.Pdf);
        var options = CreateBindings();
        options.MaxWork = 1_000;

        var error = Assert.Throws<ReportException>(() => plan.Prepare(options).Run());
        Assert.Equal("REPORT_WORK_LIMIT", error.Code);
    }

    [Fact]
    public void ASecondInvalidWorksheetDoesNotReplaceTheExistingDestination() {
        const string prefix = "LongDatasetNameWithSharedPrefix";
        string fixture = GetFixture().Replace("</DataSets>",
            $"<DataSet Name=\"{prefix}West\"><Fields><Field Name=\"Value\"><DataField>Value</DataField></Field></Fields></DataSet>"
            + $"<DataSet Name=\"{prefix}East\"><Fields><Field Name=\"Value\"><DataField>Value</DataField></Field></Fields></DataSet></DataSets>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var options = CreateBindings();
        var rows = new DataTable();
        rows.Columns.Add("Value", typeof(int));
        rows.Rows.Add(42);
        options.Data.Add(prefix + "West", rows);
        options.Data.Add(prefix + "East", rows);
        var result = RdlReport.Load(source).Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();

        byte[] existing = { 12, 34, 56, 78 };
        using var output = new MemoryStream();
        output.Write(existing, 0, existing.Length);
        output.Position = 0;
        Assert.ThrowsAny<ArgumentException>(() => result.SaveAsTabularXlsx(output));
        Assert.Equal(existing, output.ToArray());

        using var directory = new DestinationDirectory();
        string path = Path.Combine(directory.Path, "sales.xlsx");
        File.WriteAllBytes(path, existing);
        Assert.ThrowsAny<ArgumentException>(() => result.SaveAsTabularXlsx(path));
        Assert.Equal(existing, File.ReadAllBytes(path));
        Assert.Equal(path, Assert.Single(Directory.GetFileSystemEntries(directory.Path)));
    }

    private sealed class DestinationDirectory : IDisposable {
        internal DestinationDirectory() {
            Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "officeimo-report-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Path);
        }

        internal string Path { get; }

        public void Dispose() => Directory.Delete(Path, recursive: true);
    }

    private static string GetFixture() =>
        File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "RegionalSales.rdlc"));

    private static ReportRunOptions CreateBindings() {
        var data = new DataTable();
        data.Columns.Add("Region", typeof(string));
        data.Columns.Add("Amount", typeof(decimal));
        data.Rows.Add("North", 10m);
        data.Rows.Add("South", 7.5m);
        data.Rows.Add("North", 27.5m);
        return new ReportRunOptions {
            Culture = CultureInfo.GetCultureInfo("en-US"),
            Data = { ["Sales"] = data },
        };
    }
}
