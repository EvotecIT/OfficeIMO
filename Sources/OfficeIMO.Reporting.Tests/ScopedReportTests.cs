using System.Data;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Json;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class ScopedReportTests {
    [Fact]
    public void NamedTablesBindProjectedPropertiesAndDictionaryRecordsWithoutPositionalCoercion() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var report = RdlReport.Load(source);
        var map = new Dictionary<string, string> { ["Amount"] = "Price" };
        Assert.Equal("REPORT_BINDING_COLUMN", Assert.Throws<ReportException>(() =>
            report.CreateDataTable("Sales", new[] { new { Price = 1m, Region = "Hidden" } }, map)).Code);
        map.Add("Region", "Region");
        using var sales = report.CreateDataTable("Sales", new[] { new { Price = 13.75m, Region = "East" } }, map);
        using var records = report.CreateDataTable("Sales", new[] {
            new Dictionary<string, object?> { ["Region"] = "West", ["Amount"] = 25m }
        });
        sales.ImportRow(records.Rows[0]);
        using var data = new DataSet();
        data.Tables.Add(sales);
        var options = new ReportRunOptions();
        options.SetData(data);
        var prepared = report.Compile(ReportOutputs.TabularXlsx).Prepare(options);
        sales.Clear();
        using var output = prepared.Run().CopyData("Sales");
        Assert.Equal(13.75m, output.Rows[0]["Amount"]);
        Assert.Equal("West", output.Rows[1]["Region"]);
        Assert.Equal("REPORT_BINDING_COLUMN", Assert.Throws<ReportException>(() =>
            report.CreateDataTable("Sales", new[] { new { Total = 1 } })).Code);
        Assert.Equal("REPORT_ROW_LIMIT", Assert.Throws<ReportException>(() =>
            report.CreateDataTable("Sales", Enumerable.Repeat(new { Region = "A", Amount = 2m }, 2), maxRows: 1)).Code);
    }

    [Fact]
    public void EmptyColumnMappingCannotCreateAnUnbindableTable() {
        string xml = GetFixture().Replace("<DataField>Amount</DataField>", "<DataField/>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        Assert.Equal("RDL_DATA_FIELD", Assert.Throws<ReportException>(() => RdlReport.Load(source)).Code);
    }

    [Fact]
    public void ExactSummaryAddsEveryAcceptedIntegerType() {
        var sum = new OfficeIMO.Reporting.Model.ReportNumericSum();
        sum.Add(9007199254740993L, "Amount");
        sum.Add((short)2, "Amount");
        sum.Add(3UL, "Amount");
        sum.Add(1, "Amount");
        Assert.Equal(9007199254740999m, sum.Value(floating: false, "Amount"));
    }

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
        // ReportViewer paints this ten-point heading at 72 pt from the left and
        // places its baseline 81.07 pt below the top of the Letter page.
        var heading = Assert.Single(document.Pages[0].GetTextSpans(), span => span.Text.Contains("Regional"));
        Assert.InRange(heading.X, 71.9, 72.1);
        Assert.InRange(heading.Y, 710.8, 711.1);
        Assert.Equal("Helvetica", heading.BaseFont);
    }

    [Theory]
    [InlineData(typeof(long))]
    [InlineData(typeof(decimal))]
    public void RdlSumRendersExactScopedTotalsWithNullRows(Type amountType) {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var report = RdlReport.Load(source);
        using var rows = new DataTable();
        rows.Columns.Add("Region", typeof(string));
        rows.Columns.Add("Amount", amountType);
        rows.Rows.Add("Wide", Convert.ChangeType(9007199254740993L, amountType, CultureInfo.InvariantCulture));
        rows.Rows.Add("Wide", DBNull.Value);
        rows.Rows.Add("Wide", Convert.ChangeType(-9007199254740992L, amountType, CultureInfo.InvariantCulture));

        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Sales"] = rows } };
        var result = report.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        using var rendered = new MemoryStream();
        result.SaveAsPdf(rendered);
        rendered.Position = 0;
        using var pdf = PdfDocument.Load(rendered);
        string text = Regex.Replace(pdf.ExtractText(), @"\s+", " ").Trim();
        Assert.Equal("Regional sales Wide 1 Grand total 1", text);
    }

    [Fact]
    public void TightRdlHeadingChecksKerningBeforeChoosingHelvetica() {
        // At ten points the nominal Helvetica advance is 32.79 pt. The composed
        // width is 33.19 pt, so a 33 pt heading needs the document font.
        string fixture = GetFixture().Replace("Regional sales", "North 1").Replace(
            "<Top>0in</Top><Left>0in</Left><Height>0.25in</Height><Width>3in</Width>",
            "<Top>0in</Top><Left>0in</Left><Height>16pt</Height><Width>33pt</Width>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var result = RdlReport.Load(source).Compile(ReportOutputs.Pdf).Prepare(CreateBindings()).Run();
        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        using var pdf = PdfDocument.Load(output.ToArray());
        var heading = Assert.Single(pdf.Pages[0].GetTextSpans(), span => span.Text.Contains("North 1"));
        Assert.NotEqual("Helvetica", heading.BaseFont);
    }

    [Theory]
    [InlineData("Regional sales", true)]
    [InlineData("Łódź sales", false)]
    public void ExchangedRdlPreservesTextAndPagePreviewWithBothFontProfiles(string title, bool standard) {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture().Replace("Regional sales", title)));
        var definition = RdlReport.ReadExchange(RdlReport.WriteExchange(RdlReport.Load(source)));
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.Png).Prepare(CreateBindings()).Run();
        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        using var pdf = PdfDocument.Load(output.ToArray());
        Assert.Contains(title, pdf.ExtractText());
        var heading = Assert.Single(pdf.Pages[0].GetTextSpans(), span => span.Text.Contains("sales"));
        Assert.Equal(standard, heading.BaseFont == "Helvetica");
        var image = Assert.Single(result.ToPagePngs(dpi: 72d));
        using var page = new MemoryStream();
        result.SavePageAsPng(1, page, dpi: 72d);
        Assert.Equal(image.Bytes, page.ToArray());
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

    [Theory]
    [InlineData("2008")]
    [InlineData("2010")]
    [InlineData("2016")]
    public void RdlExportRetainsItsVersionBodyWidthAndNestedAggregateScopes(string version) {
        string fixture = GetFixture().Replace("<DataField>Amount</DataField>", "<DataField>SalesAmount</DataField>");
        if (version == "2008") {
            fixture = fixture.Replace("<ReportSections>", "").Replace("<ReportSection>", "")
                .Replace("</ReportSection>", "").Replace("</ReportSections>", "");
        }
        fixture = fixture.Replace("/reporting/2016/", $"/reporting/{version}/");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var originalXml = XDocument.Load(source);
        source.Position = 0;
        var definition = RdlReport.ReadExchange(RdlReport.WriteExchange(RdlReport.Load(source)));
        using var artifact = new MemoryStream();
        var conversion = RdlReport.Save(definition, artifact);
        Assert.False(conversion.HasLoss);
        Assert.True(artifact.CanWrite);
        artifact.Position = 0;

        XNamespace ns = originalXml.Root!.Name.Namespace;
        XElement originalSection = originalXml.Root.Element(ns + "ReportSections")?.Element(ns + "ReportSection") ?? originalXml.Root;
        XElement root = XDocument.Load(artifact).Root!;
        Assert.Equal(ns + "Report", root.Name);
        XElement exportedSection = root.Element(ns + "ReportSections")?.Element(ns + "ReportSection") ?? root;
        Assert.Equal(version == "2008", exportedSection == root);
        string sourceWidth = originalSection.Element(ns + "Width")!.Value;
        double widthInInches = double.Parse(sourceWidth.Substring(0, sourceWidth.Length - 2), CultureInfo.InvariantCulture);
        Assert.Equal((72 * widthInInches).ToString("0.#########", CultureInfo.InvariantCulture) + "pt",
            exportedSection.Element(ns + "Width")!.Value);
        Assert.Equal("SalesAmount", Assert.Single(root.Descendants(ns + "Field"), field =>
            (string?)field.Attribute("Name") == "Amount").Element(ns + "DataField")!.Value);

        artifact.Position = 0;
        var report = RdlReport.Load(artifact);
        var options = CreateBindings();
        options.Data["Sales"].Columns["Amount"]!.ColumnName = "SalesAmount";
        var result = report.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        using var rendered = new MemoryStream();
        result.SaveAsPdf(rendered);
        rendered.Position = 0;
        using var pdf = PdfDocument.Load(rendered);
        Assert.Equal(1, result.PageCount);
        Assert.Equal("Regional sales North 37.5 South 7.5 Grand total 45.0",
            Regex.Replace(pdf.ExtractText(), @"\s+", " ").Trim());
    }

    [Fact]
    public void RdlExportBlocksAnOmittedStoredQueryBeforeWritingAndCanExportForCallerBinding() {
        const string query = "SELECT Amount FROM ProjectedSales";
        const string binding = "Data Source=report-source";
        string fixture = GetFixture()
            .Replace("System.Data.DataSet", "SQL")
            .Replace("Local data", binding)
            .Replace("<CommandText />", $"<CommandText>{query}</CommandText>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        string exchange = RdlReport.WriteExchange(RdlReport.Load(source));
        Assert.DoesNotContain(query, exchange);
        Assert.DoesNotContain(binding, exchange);
        var report = RdlReport.ReadExchange(exchange);
        using var stream = new MemoryStream();
        var blocked = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(report, stream));
        Assert.Equal(0, stream.Length);
        Assert.Contains(blocked.Report.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_EXTERNAL_BINDING"
            && diagnostic.LossKind == OfficeConversionLossKind.Omission);

        string unsupportedFixture = fixture.Replace("</TextRuns></Paragraph></Paragraphs>",
            "</TextRuns></Paragraph></Paragraphs><CanShrink>true</CanShrink>");
        using var unsupported = new MemoryStream(Encoding.UTF8.GetBytes(unsupportedFixture));
        var unavailable = Assert.Throws<OfficeConversionException>(() =>
            RdlReport.Save(RdlReport.Load(unsupported), stream, OfficeConversionLossPolicy.Allow));
        Assert.Equal(0, stream.Length);
        Assert.Equal(new[] { "RDL_EXPORT_EXTERNAL_BINDING", "RDL_UNSUPPORTED" },
            unavailable.Report.Diagnostics.Select(diagnostic => diagnostic.Code));

        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            string path = Path.Combine(directory, "report.rdlc");
            File.WriteAllText(path, "Existing definition");
            Assert.Throws<OfficeConversionException>(() => RdlReport.Save(report, path));
            Assert.Equal("Existing definition", File.ReadAllText(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(directory)));

            var conversion = RdlReport.Save(report, path, OfficeConversionLossPolicy.Allow);
            Assert.Equal(path, conversion.OutputPath);
            Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_EXTERNAL_BINDING");
            string artifact = File.ReadAllText(path);
            Assert.DoesNotContain(query, artifact);
            Assert.DoesNotContain(binding, artifact);
            XNamespace ns = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";
            var xml = XDocument.Parse(artifact);
            Assert.Equal("System.Data.DataSet", Assert.Single(xml.Descendants(ns + "DataProvider")).Value);
            Assert.Empty(Assert.Single(xml.Descendants(ns + "CommandText")).Value);
            Assert.Equal(1, RdlReport.Load(path).Compile(ReportOutputs.Pdf).Prepare(CreateBindings()).Run().PageCount);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void RdlExportPreservesAConstantTextRunThatStartsLikeAnAggregate() {
        const string literal = "=Sum(Fields!Amount.Value, \"Sales\")";
        string fixture = GetFixture().Replace("<Value>Regional sales</Value>", $"<Value EvaluationMode=\"Constant\">{literal}</Value>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var definition = RdlReport.ReadExchange(RdlReport.WriteExchange(RdlReport.Load(source)));
        using var output = new MemoryStream();
        Assert.False(RdlReport.Save(definition, output).HasLoss);
        XNamespace ns = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";
        var heading = Assert.Single(XDocument.Load(output).Descendants(ns + "Textbox"), text => (string?)text.Attribute("Name") == "Heading");
        var element = Assert.Single(heading.Descendants(ns + "Value"));
        Assert.Equal(literal, element.Value);
        Assert.Equal("Constant", (string?)element.Attribute("EvaluationMode"));
        output.Position = 0;
        var result = RdlReport.Load(output).Compile(ReportOutputs.Pdf).Prepare(CreateBindings()).Run();
        using var rendered = new MemoryStream();
        result.SaveAsPdf(rendered);
        rendered.Position = 0;
        using var pdf = PdfDocument.Load(rendered);
        Assert.Contains(literal, pdf.ExtractText());
    }

    [Theory]
    [InlineData(" ")]
    [InlineData("<![CDATA[ ]]>")]
    public void RdlExportRetainsAWhitespaceOnlyTextRun(string sourceSpace) {
        string fixture = GetFixture().Replace("<TextRun><Value>Regional sales</Value></TextRun>",
            "<TextRun><Value>A</Value></TextRun><TextRun><Value EvaluationMode=\"Constant\">" + sourceSpace +
            "</Value></TextRun><TextRun><Value>B</Value></TextRun>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var definition = RdlReport.ReadExchange(RdlReport.WriteExchange(RdlReport.Load(source)));
        using var artifact = new MemoryStream();
        RdlReport.Save(definition, artifact);
        var report = RdlReport.Load(artifact);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(CreateBindings()).Run();
        using var rendered = new MemoryStream();
        result.SaveAsPdf(rendered);
        rendered.Position = 0;
        using var pdf = PdfDocument.Load(rendered);
        Assert.StartsWith("A B North", Regex.Replace(pdf.ExtractText(), @"\s+", " "));
    }

    [Fact]
    public void LegacyRdlExchangeCannotClaimTheOriginalDataSourceWasAssessed() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(GetFixture()));
        var exchange = JsonData.Parse(RdlReport.WriteExchange(RdlReport.Load(source)));
        var legacy = JsonData.CreateObject(exchange.Properties.Where(property => property.Key != "metadata"));
        var definition = RdlReport.ReadExchange(legacy.ToString());
        using var output = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, output));
        Assert.Equal(0, output.Length);
        Assert.Contains(error.Report.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_BINDING_UNASSESSED"
            && diagnostic.LossKind == OfficeConversionLossKind.Unassessed);
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_BINDING_UNASSESSED");
        Assert.Equal(1, RdlReport.Load(output).Compile(ReportOutputs.Pdf).Prepare(CreateBindings()).Run().PageCount);
    }

    [Theory]
    [InlineData(true, "RDL_EXPORT_FONT_SIZE")]
    [InlineData(false, "RDL_EXPORT_FIELDS")]
    public void RdlExportRejectsTargetSpecificInvalidDefinitionsBeforeWriting(bool invalidFont, string code) {
        var fixture = XDocument.Parse(GetFixture());
        XNamespace ns = fixture.Root!.Name.Namespace;
        if (invalidFont) {
            var run = Assert.Single(fixture.Descendants(ns + "TextRun"), value => value.Element(ns + "Value")?.Value == "Regional sales");
            run.Add(new XElement(ns + "Style", new XElement(ns + "FontSize", "201pt")));
        } else {
            Assert.Single(fixture.Descendants(ns + "Fields")).RemoveNodes();
            Assert.Single(fixture.Descendants(ns + "ReportItems")).Remove();
        }
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture.ToString()));
        using var output = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() =>
            RdlReport.Save(RdlReport.Load(source), output, OfficeConversionLossPolicy.Allow));
        Assert.Equal(0, output.Length);
        Assert.Contains(error.Report.Diagnostics, diagnostic => diagnostic.Code == code);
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

    [Theory]
    [InlineData("Avg", "18.75", "7.5", "15.0")]
    [InlineData("Count", "2", "1", "3")]
    [InlineData("CountDistinct", "2", "1", "3")]
    [InlineData("CountRows", "2", "1", "3")]
    [InlineData("First", "10", "7.5", "10")]
    [InlineData("Last", "27.5", "7.5", "27.5")]
    [InlineData("Max", "27.5", "7.5", "27.5")]
    [InlineData("Min", "10", "7.5", "7.5")]
    public void RegionAndDatasetAggregatesUseTheRequestedScope(string operation, string north, string south, string overall) {
        string xml = GetFixture().Replace("Sum(Fields!Amount.Value, ",
            operation == "CountRows" ? "CountRows(" : operation + "(Fields!Amount.Value, ");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        var definition = RdlReport.ReadExchange(RdlReport.WriteExchange(RdlReport.Load(source)));
        var run = definition.Compile(ReportOutputs.Pdf).Prepare(CreateBindings()).Run();
        var values = Assert.Single(run.Pages).Items.OfType<OfficeIMO.Reporting.Model.PlacedReportText>().Select(text => text.Value);
        Assert.Equal(new[] { "Regional sales", "North", north, "South", south, "Grand total " + overall }, values);
    }

    [Fact]
    public void KeepTogetherMovesBothRowsWhenOnlyTheGroupHeadingWouldFit() {
        string xml = GetFixture().Replace("<Group Name=\"RegionGroup\">",
            "<KeepTogether>true</KeepTogether><Group Name=\"RegionGroup\">");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        var definition = RdlReport.ReadExchange(RdlReport.WriteExchange(RdlReport.Load(source)));
        using var rows = definition.CreateDataTable("Sales", Enumerable.Range(1, 40).Select(i =>
            new { Region = "Group" + i, Amount = (decimal)i }));
        var options = new ReportRunOptions();
        options.SetData("Sales", rows);
        var run = definition.Compile(ReportOutputs.Pdf | ReportOutputs.Docx).Prepare(options).Run();
        Assert.Equal(3, run.PageCount);
        string[] Text(int page) => run.Pages[page].Items.OfType<OfficeIMO.Reporting.Model.PlacedReportText>().Select(item => item.Value).ToArray();
        Assert.Equal("18", Text(0).Last());
        Assert.Equal("Group19", Text(1).First());
        Assert.Equal("37", Text(1).Last());
        Assert.Equal("Group38", Text(2).First());
        Assert.EndsWith("820", Text(2).Last(), StringComparison.Ordinal);
    }

    [Fact]
    public void GrowingHeadingMovesTheGroupAndPreservesTheFollowingGapAcrossExchange() {
        string xml = GetFixture().Replace("<Textbox Name=\"Heading\">", "<Textbox Name=\"Heading\"><CanGrow>true</CanGrow>")
            .Replace("Regional sales", "Regional sales\nAnnual figures\nBusiness units");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        var definition = RdlReport.ReadExchange(RdlReport.WriteExchange(RdlReport.Load(source)));
        var run = definition.Compile(ReportOutputs.Pdf).Prepare(CreateBindings()).Run();
        var text = Assert.Single(run.Pages).Items.OfType<OfficeIMO.Reporting.Model.PlacedReportText>().ToArray();
        Assert.True(text[0].Rectangle.Height > 30);
        Assert.Equal(7.2, text[1].Rectangle.Top - text[0].Rectangle.Top - text[0].Rectangle.Height, 2);
    }

    [Fact]
    public void UnsupportedPrintBehaviorIsDiagnosedDuringCompile() {
        string unsupported = GetFixture().Replace("<Textbox Name=\"Heading\">", "<Textbox Name=\"Heading\"><CanShrink>1</CanShrink>");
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
        string fixture = GetFixture().Replace("<Textbox Name=\"Heading\">", "<Textbox Name=\"Heading\"><CanShrink>1</CanShrink>");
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

    [Theory]
    [InlineData("LongDatasetNameWithSharedPrefixWest", "LongDatasetNameWithSharedPrefixEast",
        "LongDatasetNameWithSharedPrefix", "LongDatasetNameWithSharedPr (2)")]
    // Shortening the second name to 31 characters leaves a trailing no-break space that the worksheet writer trims away.
    [InlineData("AAAAAAAAAAAAAAAAAAAAAAAAAAAAAA", "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAA\u00A0X",
        "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAA", "AAAAAAAAAAAAAAAAAAAAAAAAAAA (2)")]
    public void DatasetsSharingTheirFirstWorksheetNameCharactersGetUniqueSheetsInAReusedStream(string westName, string eastName,
        string first, string second) {
        string fixture = GetFixture().Replace("</DataSets>",
            $"<DataSet Name=\"{westName}\"><Fields><Field Name=\"Value\"><DataField>Value</DataField></Field></Fields></DataSet>"
            + $"<DataSet Name=\"{eastName}\"><Fields><Field Name=\"Value\"><DataField>Value</DataField></Field></Fields></DataSet></DataSets>");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(fixture));
        var options = CreateBindings();
        var west = new DataTable();
        west.Columns.Add("Value", typeof(int));
        west.Rows.Add(42);
        var east = west.Clone();
        east.Rows.Add(7);
        options.SetData(westName, west);
        options.SetData(eastName, east);
        var result = RdlReport.Load(source).Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();

        using var output = new MemoryStream();
        output.Write(new byte[1 << 20], 0, 1 << 20);
        result.SaveAsTabularXlsx(output);

        Assert.Equal(0, output.Position);
        using var workbook = ExcelDocument.Load(output);
        Assert.Equal(new[] { "Sales", first, second }, workbook.Sheets.Select(sheet => sheet.Name).ToArray());
        Assert.Equal(42, workbook.GetSheet(first).Cell(2, 1).GetValue<int>());
        Assert.Equal(7, workbook.GetSheet(second).Cell(2, 1).GetValue<int>());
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
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Sales"] = data },
        };
    }
}
