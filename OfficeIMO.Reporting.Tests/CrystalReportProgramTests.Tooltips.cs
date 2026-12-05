using System.Data;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string FieldToolTip = "=Help for \"Å\" <parts> & accessories";

    [Fact]
    public void NativeFieldTooltipSurvivesBothHtmlViewsAndEditableRdl() {
        using var native = NativeToolTipReport();
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "First row");
        rows.Rows.Add((short)8, "Second row");
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.FixedHtml | ReportOutputs.FlowHtml | ReportOutputs.Pdf | ReportOutputs.TabularXlsx)
            .Prepare(options).Run();
        Assert.Equal(2, result.PageCount);
        Assert.Equal(new[] { "First row", "Second row" }, Assert.Single(result.Tables).Rows.Cast<DataRow>()
            .Select(row => Assert.IsType<string>(row["Items.Label"])));

        using var flow = new MemoryStream();
        result.SaveAsFlowHtml(flow);
        flow.Position = 0;
        Assert.Equal(new[] { "First row", "Second row" }, XDocument.Load(flow).Descendants("dd")
            .Where(item => (string?)item.Attribute("title") == FieldToolTip).Select(item => item.Value));

        using var fixedHtml = new MemoryStream();
        result.SaveAsFixedHtml(fixedHtml, dpi: 72);
        string markup = Encoding.UTF8.GetString(fixedHtml.ToArray());
        var pages = Regex.Matches(markup, "<section class=\"report-page[^>]+>.*?</section>").Cast<Match>().ToArray();
        Assert.Equal(2, pages.Length);
        foreach (Match page in pages) {
            Match region = Assert.Single(Regex.Matches(page.Value, "<span[^>]+title=\"([^\"]*)\"[^>]*></span>").Cast<Match>());
            Assert.Equal(FieldToolTip, WebUtility.HtmlDecode(region.Groups[1].Value));
            Assert.Contains("left:10pt;top:10pt;width:250pt;height:20pt", region.Value);
            Assert.Contains("data:image/png;base64,", page.Value);
        }

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var pdfDocument = PdfDocument.Load(pdf.ToArray());
        Assert.Equal(new[] { "First row", "Second row" },
            pdfDocument.ExtractText().Split(new[] { '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries));

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        rdl.Position = 0;
        var document = XDocument.Load(rdl);
        XNamespace ns = document.Root!.Name.Namespace;
        var textbox = Assert.Single(document.Descendants(ns + "Textbox"));
        Assert.Equal("=Fields!Items_Label.Value", Assert.Single(textbox.Descendants(ns + "Value")).Value);
        Assert.Equal("=\"=Help for \"\"Å\"\" <parts> & accessories\"", textbox.Element(ns + "ToolTip")?.Value);
    }

    [Theory]
    [InlineData("wrong-slot", "Conditional formatting")]
    [InlineData("conditional-visibility", "Tooltip on a suppressed or conditional object")]
    public void NativeFieldTooltipRequiresItsOwnSlotOnAnUnconditionallyVisibleField(string variant, string reason) {
        using var native = NativeToolTipReport(slot: variant == "wrong-slot" ? 7 : 6, conditional: variant == "conditional-visibility");
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        Assert.Empty(definition.Compile(ReportOutputs.TabularXlsx).Diagnostics);
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.FixedHtml));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains(reason, error.Message);
    }

    [Theory]
    [InlineData(true, "Static field tooltip formula")]
    [InlineData(false, "Declarative formula value width")]
    public void NativeFieldTooltipRequiresAnExactLiteralAndMatchingValueMetadata(bool dynamic, string reason) {
        using var native = NativeToolTipReport(dynamic: dynamic, wrongWidth: !dynamic);
        var error = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(reason, error.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeFieldTooltipTreatsBothEmptyStringRecordsAsAClearedProperty(bool deferred) {
        using var native = NativeToolTipReport(empty: true, deferred: deferred);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Visible value");
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.FlowHtml).Prepare(options).Run();
        using var flow = new MemoryStream();
        result.SaveAsFlowHtml(flow);
        flow.Position = 0;
        var field = Assert.Single(XDocument.Load(flow).Descendants("dd"));
        Assert.Equal("Visible value", field.Value);
        Assert.Null(field.Attribute("title"));
    }

    private static MemoryStream NativeToolTipReport(int slot = 6, bool conditional = false, bool dynamic = false, bool wrongWidth = false,
        bool empty = false, bool deferred = false) {
        string value = empty ? string.Empty : FieldToolTip;
        string formula = "'" + value + "'" + (dynamic ? " + 'suffix'" : string.Empty);
        int width = value.Length + 1 + (wrongWidth ? 1 : 0);
        byte[] condition = Record(0x0077, Record(0x0076, Record(0x0071, Name("Tool_Tip_Text"), [11],
            Word(deferred ? 255 : width), Dword(1), [0], Dword(deferred ? 0x1fffe : 2 * width)),
            Word(0), FormulaSource(formula), [6, 23], new byte[18]), new byte[4]);
        byte[] properties = Enumerable.Range(0, 14).SelectMany(index => index switch {
            0 when conditional => Reference("@Object_Visibility", 1, 8),
            _ when index == slot => Reference("@Tool_Tip_Text", 1, 7),
            _ => Reference(string.Empty, 0, 0xffff)
        }).ToArray();
        byte[] content = [.. DeclarativeDefinition(extraFormulas: [.. condition,
                .. conditional ? PrintCondition("Object_Visibility", 22, "0 = CurrentFieldValue", []) : []]),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, pageHeight: 1800, detailHeight: 1050,
                displayedDetail: ("@Description", 3, false, properties))];
        return BlankSectionReport(content);
    }
}
