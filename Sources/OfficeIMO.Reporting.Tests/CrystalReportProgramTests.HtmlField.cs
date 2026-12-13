using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(850, true)]
    [InlineData(400, false)]
    public void HtmlFieldClipsAtTheHeaderBoundaryAndKeepsFormattedRuns(int height, bool fits) {
        byte[] heading = Calculated("PrintedMessage", "'First<br><b>Second</b>'", CrystalSavedFieldType.String, false, false, [], textBytes: 46);
        byte[] source = [.. Record(0x0064, Word(14), new byte[3]), .. DeclarativeDefinition(extraFormulas: heading)];
        var limits = new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var layout = RecordScopedPageLayout(headerName: "@PrintedMessage", headerIndex: 7, headerHeight: height, headerInterpretation: 2,
            includeReportFooter: false, conditionalPageHeader: false, pageHeight: 3600);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1, "Record");
        var options = new ReportData();
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);
        var output = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlPages).Prepare(options).Run();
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
