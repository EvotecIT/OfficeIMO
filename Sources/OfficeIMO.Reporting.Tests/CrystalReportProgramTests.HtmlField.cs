using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Rtf;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private static ReportDocument HtmlHeader(string markup, int height, bool letter = false) {
        byte[] heading = Calculated("PrintedMessage", "'" + markup + "'", CrystalSavedFieldType.String, false, false, [], textBytes: (markup.Length + 1) * 2);
        byte[] source = [.. Record(0x0064, Word(14), new byte[3]), .. DeclarativeDefinition(extraFormulas: heading)];
        var limits = new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var layout = RecordScopedPageLayout(headerName: "@PrintedMessage", headerIndex: 7, headerHeight: height, headerInterpretation: 2,
            includeReportFooter: false, conditionalPageHeader: false, pageHeight: 3600,
            pageRecords: letter ? [.. Record(0x0066, new byte[3], Dword(720), Dword(720), Dword(720), Dword(720)),
                .. Record(0x018e, Dword(12240), Dword(15840), UnsetTextReferences(4), Word(1))] : null);
        return CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
    }

    private static ReportResult RenderHeader(ReportDocument definition, ReportOutputs outputs) {
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(1, "Record");
        var options = new ReportData();
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);
        return definition.Compile(outputs).Prepare(options).Run();
    }

    [Fact]
    public void NestedHtmlStylesReachTheWritersAndEndAtTheMatchingTag() {
        var definition = HtmlHeader("<font color=\"#3c7fAA\"><i><u>Styled</u></i></font>Plain", 850, letter: true);
        var output = RenderHeader(definition, ReportOutputs.HtmlPages | ReportOutputs.Rtf | ReportOutputs.Word
            | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelPages);
        var title = Assert.Single(output.Pages).Items.OfType<PlacedReportText>().First();
        Assert.Equal("StyledPlain", title.Value);
        Assert.Collection(title.StyledRuns!,
            styled => Assert.Equal(("Styled", 0x3c7faa, true, true), (styled.Text, styled.TextRgb, styled.Italic, styled.Underline)),
            plain => Assert.Equal(("Plain", title.Appearance.TextRgb, false, false), (plain.Text, plain.TextRgb, plain.Italic, plain.Underline)));

        using var html = new MemoryStream();
        output.SaveAsFixedHtml(html);
        html.Position = 0;
        var style = (string)Assert.Single(XDocument.Load(html).Descendants(), x => x.Value == "Styled").Attribute("style")!;
        Assert.Contains("font-style:italic", style);
        Assert.Contains("text-decoration:underline", style);
        Assert.Contains("#3c7faa", style, StringComparison.OrdinalIgnoreCase);

        using var flow = new MemoryStream();
        output.SaveAsFlowHtml(flow);
        flow.Position = 0;
        var emphasis = Assert.Single(XDocument.Load(flow).Descendants(), x => x.Name.LocalName == "em");
        Assert.Equal("Styled", Assert.Single(emphasis.Elements(), x => x.Name.LocalName == "u").Value);

        using var excel = new MemoryStream();
        output.SaveAsLayoutXlsx(excel);
        using var workbook = new ZipArchive(excel, ZipArchiveMode.Read);
        using var sheet = workbook.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var rich = Assert.Single(XDocument.Load(sheet).Descendants(), x => x.Name.LocalName == "r" && x.Value == "Styled");
        Assert.Contains(rich.Descendants(), x => x.Name.LocalName == "i");
        Assert.Contains(rich.Descendants(), x => x.Name.LocalName == "u");

        using var word = new MemoryStream();
        output.SaveAsDocx(word);
        using var package = new ZipArchive(word, ZipArchiveMode.Read);
        using var part = package.GetEntry("word/document.xml")!.Open();
        var body = XDocument.Load(part);
        XNamespace w = body.Root!.Name.Namespace;
        var properties = Assert.Single(body.Descendants(w + "r"), r => r.Value == "Styled").Element(w + "rPr")!;
        Assert.NotNull(properties.Element(w + "i"));
        Assert.NotNull(properties.Element(w + "u"));
        Assert.Equal("3C7FAA", (string?)properties.Element(w + "color")?.Attribute(w + "val"));

        using var rtf = new MemoryStream();
        output.SaveAsRtf(rtf);
        rtf.Position = 0;
        var run = Assert.Single(RtfDocument.Load(rtf).Blocks.OfType<RtfParagraph>().SelectMany(p => p.Runs), r => r.Text == "Styled");
        Assert.True(run.Italic);
        Assert.True(run.Underline);
    }

    [Theory]
    [InlineData(850, true)]
    [InlineData(400, false)]
    public void HtmlFieldClipsAtTheHeaderBoundaryAndKeepsFormattedRuns(int height, bool fits) {
        var definition = HtmlHeader("First<br><b>Second</b>", height);
        var output = RenderHeader(definition, ReportOutputs.Pdf | ReportOutputs.HtmlPages);
        var title = Assert.Single(output.Pages).Items.OfType<PlacedReportText>().First();
        Assert.Equal("First\nSecond", title.Value);
        Assert.Equal(title.Value, title.ScalarValue);
        Assert.Equal("Second", Assert.Single(title.StyledRuns!, run => run.Bold).Text);

        using var rendered = new MemoryStream();
        output.SaveAsPdf(rendered);
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(rendered.ToArray());
        var lines = pdf.ExtractText().Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(fits ? new[] { "First", "Second", "Record" } : new[] { "First", "Record" }, lines);
        using var html = new MemoryStream();
        output.SaveAsFixedHtml(html);
        html.Position = 0;
        var body = XDocument.Load(html);
        var bold = Assert.Single(body.Descendants(), x => x.Value == "Second"
            && ((string?)x.Attribute("style"))?.Contains("font-weight:bold") == true);
        string classes = (string)bold.Parent!.Attribute("class")!;
        Assert.Contains("report-clip", classes);
        Assert.DoesNotContain("report-line", classes);
        Assert.Contains(body.Descendants(), x => x.Value == "Record");
        using var rdl = new MemoryStream();
        var failure = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_HTML_FIELD");
        Assert.Equal(0, rdl.Length);
    }

    [Theory]
    [InlineData("<img src='private'>")]
    [InlineData("<b>unclosed")]
    [InlineData("<b><i>x</b></i>")]
    [InlineData("<font color=\"#00zz11\">x</font>")]
    [InlineData("<span style='background:url(any)'>X</span>")]
    [InlineData("</b>")]
    [InlineData("&lt;b&gt;")]
    [InlineData(null)]
    public void HtmlFieldRejectsUnqualifiedMarkupBeforePlacement(string? markup) {
        markup ??= string.Concat(Enumerable.Repeat("<br>", 1025));
        var item = new ReportTextItem(new ReportRectangle(0, 0, 120, 40), [new CrystalStaticExpression(markup)], 9) {
            InterpretInlineHtml = true
        };
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 100000);
        var error = Assert.Throws<ReportException>(() => item.Measure(scope, 120, 40, default).ToArray());
        Assert.Equal("REPORT_HTML_FIELD_UNSUPPORTED", error.Code);
        Assert.DoesNotContain(markup, error.Message);
    }
}
