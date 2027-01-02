using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(true, "en-US", "1,234.50", "10.00")]
    [InlineData(true, "de-DE", "1.234,50", "10,00")]
    [InlineData(false, "en-US", "Base (Mængde)", "Second")]
    public void NativeDisplayFormulaRendersRecordTextAndPreservesTabularValues(bool numeric, string culture, string first, string second) {
        using var source = NativeDisplayReport(numeric);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add(numeric ? "Items.Foreign" : "Items.LineKind", numeric ? typeof(double) : typeof(string));
        rows.Rows.Add(42d, "Base", numeric ? (object)1234.5d : "A");
        rows.Rows.Add(10d, "Second", numeric ? (object)0d : "N");
        var options = new ReportData { Tables = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo(culture) };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelPages | ReportOutputs.ExcelData)
            .Prepare(options).Run();

        var text = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { first, second }, text.Select(item => item.Value));
        Assert.Equal(numeric ? (object)42d : "Base", text[0].ScalarValue);
        Assert.Equal(42d, Assert.Single(result.Tables).Rows[0]["Items.Code"]);
        Assert.Equal("Base", Assert.Single(result.Tables).Rows[0]["Items.Label"]);
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        pdf.Position = 0;
        using var rendered = PdfDocument.Load(pdf);
        string renderedText = rendered.ExtractText();
        Assert.Contains(first, renderedText);
        Assert.Contains(second, renderedText);

        using var html = new MemoryStream();
        result.SaveAsFlowHtml(html);
        html.Position = 0;
        var body = XDocument.Load(html).Root!.Element("body")!;
        Assert.Contains(body.Descendants(), element => !element.HasElements && element.Value == first);
        Assert.Contains(body.Descendants(), element => !element.HasElements && element.Value == second);

        using var tabular = new MemoryStream();
        result.SaveAsTabularXlsx(tabular);
        tabular.Position = 0;
        using var dataBook = new ZipArchive(tabular, ZipArchiveMode.Read);
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        using var sheet = dataBook.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var code = Assert.Single(XDocument.Load(sheet).Descendants(ns + "c"), cell => (string?)cell.Attribute("r") == "A2");
        Assert.True((string?)code.Attribute("t") is null or "n");
        Assert.Equal(42d, (double?)code.Element(ns + "v"));

        using var workbook = new MemoryStream();
        var blocked = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(workbook));
        Assert.Contains("original typed value", blocked.Message);
        Assert.Equal(0, workbook.Length);
        var conversion = result.SaveAsLayoutXlsx(workbook, OfficeLossPolicy.Report, default);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "REPORT_XLSX_DISPLAY_STRING"
            && item.LossKind == OfficeConversionLossKind.Omission);
        workbook.Position = 0;
        using var layoutBook = new ZipArchive(workbook, ZipArchiveMode.Read);
        using var strings = layoutBook.GetEntry("xl/sharedStrings.xml")!.Open();
        Assert.Equal(new[] { first, second }, XDocument.Load(strings).Descendants(ns + "t").Select(item => item.Value));

        using var rdl = new MemoryStream();
        var export = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        Assert.Contains(export.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_DISPLAY_STRING_VALUE" &&
            item.LossKind == OfficeConversionLossKind.Omission);
        var document = XDocument.Load(rdl);
        XNamespace rdlNs = document.Root!.Name.Namespace;
        var run = Assert.Single(document.Descendants(rdlNs + "TextRun"));
        string value = Assert.Single(run.Elements(rdlNs + "Value")).Value;
        Assert.Contains(numeric ? "Fields!Items_Foreign.Value" : "Fields!Items_LineKind.Value", value);
        Assert.Contains(numeric ? "Fields!Items_Code.Value" : "Fields!Items_Label.Value", value);
        Assert.Empty(run.Descendants(rdlNs + "Format"));
    }

    [Fact]
    public void RdlBlankDetailUsesTheDisplayedAmountAndVisibilityUsesTheRawAmount() {
        using var source = NativeDisplayReport(numeric: true, suppressBlankDetail: true, suppressRawZero: true);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Foreign", typeof(double));
        rows.Rows.Add(42d, "Blank display", DBNull.Value);
        rows.Rows.Add(0d, "Hidden raw zero", 500d);
        rows.Rows.Add(DBNull.Value, "Display despite missing raw value", 1234.5d);
        rows.Rows.Add(10d, "Ordinary amount", 0d);
        var options = new ReportData { Tables = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var items = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { "1,234.50", "10.00" }, items.Select(item => item.Value));
        Assert.Null(items[0].ScalarValue);
        Assert.Equal(10d, items[1].ScalarValue);
        Assert.Equal(25d, items[1].Rectangle.Top - items[0].Rectangle.Top);

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        var document = XDocument.Load(rdl);
        XNamespace ns = document.Root!.Name.Namespace;
        string row = Assert.Single(document.Descendants(ns + "TablixMember").Elements(ns + "Visibility").Elements(ns + "Hidden")).Value;
        string box = Assert.Single(document.Descendants(ns + "Textbox").Elements(ns + "Visibility").Elements(ns + "Hidden")).Value;
        Assert.Contains("Fields!Items_Foreign.Value", row);
        Assert.Contains("Fields!Items_Code.Value", box);
        Assert.DoesNotContain("Fields!Items_Foreign.Value", box);
    }

    [Fact]
    public void NativeDisplayFormulaRejectsAnUnqualifiedAttachment() {
        using var source = NativeDisplayReport(numeric: true, conditionSlot: 11);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
    }

    [Fact]
    public void NativeDisplayFormulaReportsWhenLayoutXlsxReplacesANullValue() {
        using var source = NativeDisplayReport(numeric: true);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Foreign", typeof(double));
        rows.Rows.Add(DBNull.Value, "Missing amount", 1234.5d);
        var options = new ReportData { Tables = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.ExcelPages | ReportOutputs.ExcelData).Prepare(options).Run();

        Assert.True(Assert.Single(result.Tables).Rows[0].IsNull("Items.Code"));
        Assert.Equal("1,234.50", Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>()).Value);
        using var output = new MemoryStream();
        var error = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output));
        Assert.Contains("original typed value", error.Message);
        Assert.Equal(0, output.Length);
        var conversion = result.SaveAsLayoutXlsx(output, OfficeLossPolicy.Report, default);
        Assert.Single(conversion.Diagnostics, item => item.Code == "REPORT_XLSX_DISPLAY_STRING"
            && item.LossKind == OfficeConversionLossKind.Omission);
    }

    [Theory]
    [InlineData("ToText(CurrentFieldValue, 2)", "1,234.50 EUR")]
    [InlineData("ToText(CurrentFieldValue, 0, '')", "1235 EUR")]
    [InlineData("ToText(CurrentFieldValue, 2, ' ')", "1 234.50 EUR")]
    [InlineData("Dim amount As Number\namount = CurrentFieldValue\nFormula = CStr(amount, 2)", "1,234.50 EUR", true)]
    public void NumericDisplayFormatsCurrentValueWithoutChangingTheDataset(string format, string display, bool basic = false) {
        using var source = NativeDisplayReport(numeric: true, currentNumber: format, basic: basic);
        var definition = CrystalReport.Load(source);
        using var rows = definition.CreateDataTable("Records");
        var data = rows.NewRow();
        data["Items.Code"] = 1234.5d;
        data["Items.Label"] = "EUR";
        rows.Rows.Add(data);
        var options = new ReportData { Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();
        var text = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>());
        Assert.Equal(display, text.Value);
        Assert.Equal(1234.5d, text.ScalarValue);
        Assert.Equal(1234.5d, Assert.Single(result.Tables).Rows[0]["Items.Code"]);
        Assert.Equal(",", options.Culture.NumberFormat.NumberGroupSeparator);
    }

    [Theory]
    [InlineData(2, 5, "7.00 CAD")]
    [InlineData(2, -2, null)]
    public void ReportFooterDisplayUsesTheSumAndLastRowAndSuppressesZeroBeforeFormatting(int first, int last, string? expected) {
        using var source = NativeDisplayReport(numeric: true, suppressRawZero: true,
            currentNumber: "ToText(CurrentFieldValue, 2)", summary: true);
        var definition = CrystalReport.Load(source);
        using var rows = definition.CreateDataTable("Records");
        foreach (var item in new[] { (first, "USD"), (last, "CAD") }) {
            var row = rows.NewRow();
            row["Items.Code"] = (double)item.Item1;
            row["Items.Label"] = item.Item2;
            rows.Rows.Add(row);
        }
        var options = new ReportData { Culture = CultureInfo.InvariantCulture };
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();
        var values = result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
            .Where(item => item.HasDisplayOverride).ToArray();
        if (expected is null) Assert.Empty(values);
        else {
            var total = Assert.Single(values);
            Assert.Equal(expected, total.Value);
            Assert.Equal((double)(first + last), total.ScalarValue);
        }
        Assert.Equal(2, Assert.Single(result.Tables).Rows.Count);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PrintConditionsCannotResampleACalculatedValueThroughAnAlias(bool currentField) {
        byte[] properties = [.. Reference("@Object_Visibility", 1, 9), .. UnsetTextReferences(13)];
        byte[] formulas = [
            .. Calculated("Sample", "If {Items.Code} <> 0 Then Rnd() Else 0", CrystalSavedFieldType.Number,
                false, true, [Reference("Items.Code", 0, 0)]),
            .. Calculated("Alias", "{@Sample}", CrystalSavedFieldType.Number, false, true, [Reference("@Sample", 1, 7)]),
            .. (currentField ? PrintCondition("Object_Visibility", 22, "CurrentFieldValue = 0", [])
                : PrintCondition("Object_Visibility", 22, "{@Alias} = 0", [Reference("@Alias", 1, 8)], 1))
        ];
        using var source = BlankSectionReport([
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: formulas),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false,
                displayedDetail: currentField ? ("@Alias", 8, true, properties) : ("@Price", 2, true, properties))
        ]);
        var report = CrystalReport.Load(source);
        report.Compile(ReportOutputs.ExcelData);
        var failure = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(currentField ? "Unstable calculated field" : "stable across layout passes", failure.Message);
    }

    private static MemoryStream NativeDisplayReport(bool numeric, int conditionSlot = 10, bool suppressBlankDetail = false,
        bool suppressRawZero = false, string? currentNumber = null, bool summary = false, bool basic = false) {
        byte[] metadata = numeric ? [11, 0, 152, 0, 0, 0, 1, 0, 0, 0, 1, 48] : [11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254];
        byte[] flags = new byte[18];
        flags[1] = 1;
        if (!numeric) flags[9] = 1;
        string formula = numeric
            ? "If {Items.Foreign} <> 0 Then (ToText({Items.Foreign})) Else (ToText({Items.Code}))"
            : "If ({Items.LineKind} = 'A') Then CurrentFieldValue + ' (' + {@Caption} + ')' Else CurrentFieldValue";
        byte[] dependencies = numeric
            ? [.. Reference("Items.Foreign", 0, 2), .. Reference("Items.Code", 0, 0)]
            : [.. Reference("Items.LineKind", 0, 2), .. Reference("@Caption", 1, 0)];
        if (currentNumber is not null) {
            metadata = [11, 0, 140, 0, 0, 0, 1, 0, 0, 0, 1, 24];
            flags[15] = 1;
            if (basic) flags[14] = 1;
            formula = currentNumber + (basic ? " & \" \" & {Items.Label}" : " + ' ' + {Items.Label}");
            dependencies = Reference("Items.Label", 0, 1);
        }
        byte[] condition = Record(0x0077, Record(0x0076, Record(0x0071, Name("Display_String"), metadata),
            Word(currentNumber is null ? 2 : 1), dependencies, FormulaSource(formula), [6, 23], flags), new byte[4]);
        byte[] slots = Enumerable.Range(0, 14).SelectMany(slot => slot switch {
            0 when suppressRawZero => Reference("@Object_Visibility", 1, 8),
            _ when slot == conditionSlot => Reference("@Display_String", 1, 7),
            _ => Reference(string.Empty, 0, 0xffff)
        }).ToArray();
        byte[] source = [.. summary ? Record(0x0064, Word(14), new byte[3]) : [],
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: [.. condition,
                .. (suppressRawZero ? PrintCondition("Object_Visibility", 22,
                    summary ? "CurrentFieldValue = 0" : "0 = CurrentFieldValue", []) : [])],
                extraFields: currentNumber is not null ? null : numeric ? Field("Foreign", CrystalSavedFieldType.Number) : Field("LineKind", CrystalSavedFieldType.String)),
            .. summary ? NativeRecordSummary(0, "Items.Code", 0, 6, 8, 0) : [],
            .. summary ? RecordScopedPageLayout(includePageHeader: false, footerName: "Sum of Items.Code", footerPool: 2,
                footerIndex: 0, numericFurniture: true, footerConditions: slots)
                : RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false,
                suppressBlank: (false, suppressBlankDetail),
                displayedDetail: numeric ? ("@Price", 2, true, slots) : ("@Description", 3, false, slots))];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(source)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }
}
