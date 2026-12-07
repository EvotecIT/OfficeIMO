using System.Data;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Core;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void DormantNativeTextBorderColorKeepsTheTextWithoutPaintingABorder() {
        var prepared = RunNativeTextBorder(ReadNativeTextBorder(0x00e0e0e0, [0, 0, 0, 0]), ReportOutputs.Pdf);
        var text = Assert.IsType<PlacedReportText>(Assert.Single(Assert.Single(prepared.Pages).Items));
        Assert.Equal("Special line", text.Value);
        Assert.False(text.Appearance.Frame);
        Assert.Equal(ReportLineStyle.None, text.Decoration.Top);
        using var pdf = new MemoryStream();
        prepared.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var drawing = rendered.Render.Drawing(1);
        var background = Assert.Single(drawing.Shapes);
        Assert.Equal((0d, 0d, drawing.Width, drawing.Height),
            (background.X, background.Y, background.Shape.Width, background.Shape.Height));
        Assert.Null(background.Shape.StrokeColor);

        var unsupported = Assert.Throws<ReportException>(() => ReadNativeTextBorder(0x01000000, [0, 0, 1, 0]).Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", unsupported.Code);
        Assert.Contains("Unqualified border color", unsupported.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void VisibleNativeTextBorderKeepsItsColorAndEdgesAcrossOutputs(bool frame) {
        var definition = ReadNativeTextBorder(0x00800000, frame ? [1, 1, 1, 1] : [0, 0, 0, 1]);
        var result = RunNativeTextBorder(definition, ReportOutputs.Pdf | ReportOutputs.LayoutXlsx);
        var text = Assert.IsType<PlacedReportText>(Assert.Single(Assert.Single(result.Pages).Items));
        Assert.Equal("Special line", text.Value);
        Assert.Equal(0, text.Appearance.TextRgb);
        Assert.Equal(frame, text.Appearance.Frame);
        Assert.Equal(frame ? ReportLineStyle.None : ReportLineStyle.Single, text.Decoration.Bottom);

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var stroke = Assert.Single(rendered.Render.Drawing(1).Shapes, shape => shape.Shape.StrokeColor is not null);
        Assert.Equal(OfficeColor.FromRgb(0, 0, 128), stroke.Shape.StrokeColor);
        Assert.Equal(frame ? text.Rectangle.Left + .5 : text.Rectangle.Left, stroke.X, 3);
        Assert.Equal(frame ? text.Rectangle.Top + .5 : text.Rectangle.Top + text.Rectangle.Height - .25, stroke.Y, 3);

        using var xlsx = new MemoryStream();
        result.SaveAsLayoutXlsx(xlsx, OfficeConversionLossPolicy.Allow);
        xlsx.Position = 0;
        using var workbook = new ZipArchive(xlsx, ZipArchiveMode.Read, leaveOpen: true);
        using var sheetPart = workbook.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        using var stylePart = workbook.GetEntry("xl/styles.xml")!.Open();
        var sheet = XElement.Load(sheetPart);
        var styles = XElement.Load(stylePart);
        XNamespace x = styles.Name.Namespace;
        var formats = styles.Element(x + "cellXfs")!.Elements(x + "xf").ToArray();
        var borders = styles.Element(x + "borders")!.Elements(x + "border").ToArray();
        var visibleEdges = sheet.Descendants(x + "c").Select(cell => (int?)cell.Attribute("s") ?? 0).Distinct()
            .SelectMany(id => borders[(int)formats[id].Attribute("borderId")!].Elements())
            .Where(edge => edge.Attribute("style") is not null).ToArray();
        Assert.Equal(frame ? ["bottom", "left", "right", "top"] : new[] { "bottom" },
            visibleEdges.Select(edge => edge.Name.LocalName).Distinct().OrderBy(name => name, StringComparer.Ordinal));
        Assert.All(visibleEdges, edge => Assert.Equal("FF000080", (string?)edge.Element(x + "color")?.Attribute("rgb")));

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        rdl.Position = 0;
        var report = XElement.Load(rdl);
        XNamespace r = report.Name.Namespace;
        var boxBorder = Assert.Single(report.Descendants(r + (frame ? "Border" : "BottomBorder")),
            element => (string?)element.Element(r + "Color") == "#000080");
        Assert.Equal("Solid", (string?)boxBorder.Element(r + "Style"));
    }

    private static ReportDefinition ReadNativeTextBorder(int color, byte[] sides) {
        byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(
            includePageHeader: false, includeReportFooter: false, detailBorder: (color, sides))];
        using var source = BlankSectionReport(contents);
        return CrystalReportImport.LoadReport(source, [], useSavedData: false, 360).Definition;
    }

    private static ReportResult RunNativeTextBorder(ReportDefinition definition, ReportOutputs outputs) {
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Special line");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        return definition.Compile(outputs).Prepare(options).Run();
    }
}
