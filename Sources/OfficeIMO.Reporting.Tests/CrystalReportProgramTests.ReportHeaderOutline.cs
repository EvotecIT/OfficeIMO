using System.Data;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeRoundedReportHeaderOutlineRetainsItsStrokeAndTransparentInterior() {
        var definition = ReadNativeReportHeaderOutline();
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= 5; i++) rows.Rows.Add(i, $"Row {i}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.LayoutXlsx).Prepare(options).Run();
        Assert.Equal(2, result.PageCount);
        var placed = Assert.Single(result.Pages[0].Items.OfType<PlacedReportFilledBox>());
        Assert.Equal(17.975, placed.CornerRadius, 3);
        Assert.DoesNotContain(result.Pages[1].Items, item => item is PlacedReportFilledBox);

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var blue = OfficeColor.FromRgb(0, 64, 128);
        var outline = Assert.Single(rendered.Render.Drawing(1).Shapes, shape => shape.Shape.StrokeColor == blue);
        Assert.Null(outline.Shape.FillColor);
        Assert.Equal(2d, outline.Shape.StrokeWidth);
        Assert.Equal(137.6d, outline.X, 2);
        Assert.Equal(82d, outline.Y, 2);
        Assert.Equal(246d, outline.Shape.Width, 2);
        Assert.Equal(35.95d, outline.Shape.Height, 2);

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_BOX_ROUNDING");
        var xml = XDocument.Load(rdl);
        XNamespace ns = xml.Root!.Name.Namespace;
        var border = Assert.Single(xml.Descendants(ns + "Border"), candidate => candidate.Element(ns + "Color")?.Value == "#004080");
        Assert.Equal("2pt", border.Element(ns + "Width")?.Value);
        Assert.Null(border.Parent!.Element(ns + "BackgroundColor"));

        using var xlsx = new MemoryStream();
        xlsx.WriteByte(42);
        Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(xlsx, OfficeConversionLossPolicy.Block, default));
        Assert.Equal(new byte[] { 42 }, xlsx.ToArray());
        xlsx.SetLength(0);
        var workbook = result.SaveAsLayoutXlsx(xlsx, OfficeConversionLossPolicy.Allow, default);
        Assert.Contains(workbook.Diagnostics, issue => issue.Code == "REPORT_XLSX_BOX_ROUNDING");
        Assert.Contains(workbook.Diagnostics, issue => issue.Code == "REPORT_XLSX_BOX_OUTLINE");
        xlsx.Position = 0;
        using var package = new ZipArchive(xlsx, ZipArchiveMode.Read);
        using var styles = package.GetEntry("xl/styles.xml")!.Open();
        var styleSheet = XElement.Load(styles);
        XNamespace x = styleSheet.Name.Namespace;
        var borders = styleSheet.Element(x + "borders")!.Elements().ToArray();
        var outlined = styleSheet.Element(x + "cellXfs")!.Elements().Where(format => borders[(int)format.Attribute("borderId")!]
            .Descendants(x + "color").Any(color => (string?)color.Attribute("rgb") == "FF004080")).ToArray();
        Assert.NotEmpty(outlined);
        Assert.All(outlined, style => Assert.Equal(0, (int)style.Attribute("fillId")!));
    }

    [Theory]
    [InlineData(1, 375, "Box section reference")]
    [InlineData(0, 350, "box rounding")]
    public void NativeRoundedReportHeaderOutlineChecksItsEndpointAndCornerFields(int endSection, int secondCorner, string message) {
        var definition = ReadNativeReportHeaderOutline(endSection, secondCorner);
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains(message, error.Message);
    }

    [Fact]
    public void FilledReportHeaderBoxKeepsItsRoundedFillWithoutAnOutline() {
        var definition = ReadNativeReportHeaderOutline(secondCorner: 180, filled: true);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "Detail");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var box = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportFilledBox>());
        Assert.Equal(0xc0c0c0, box.FillRgb);
        Assert.Equal(9d, box.CornerRadius);
        Assert.Null(box.Stroke);
    }

    private static ReportDefinition ReadNativeReportHeaderOutline(int endSection = 0, int secondCorner = 375, bool filled = false) {
        byte[] box = [
            .. Record(0x00ac, Record(0x00a9, Record(0x009e, Dword(4920), Dword(719), new byte[8], Name("Header outline"), Dword(-1),
                Record(0x0151), Record(0x0165), Name(string.Empty), new byte[10], [0, 1, 0], Enumerable.Repeat(byte.MaxValue, 8).ToArray()),
                Word(endSection), Word(7472), Word(2159), Word(0)), Word(1)),
            .. Record(0x00be, Word(2552), Word(1440)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, filled ? new byte[10] : [1, 1, 1, 1, 0, 0, 0, 0, 0, 0],
                Dword(filled ? 0 : 0x00804000), Dword(filled ? 0xc0c0c0 : -1),
                Dword(filled ? 20 : 40), [1, 0, 0, 1], Word(filled ? 180 : 375), Word(secondCorner), Dword(0)), UnsetTextReferences(11)),
            .. Record(0x00ad)
        ];
        byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
            pageHeight: 4500, detailHeight: 500, reportHeaderBands: [(2240, box, false)])];
        using var input = BlankSectionReport(contents);
        return CrystalReportImport.LoadReport(input, [], useSavedData: false, 360).Definition;
    }
}
