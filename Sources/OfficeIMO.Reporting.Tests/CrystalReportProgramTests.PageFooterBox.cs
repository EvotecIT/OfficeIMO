using System.Data;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeFooterBoxRepeatsItsStrokeAndFillAcrossEditableOutputs() {
        var definition = ReadOutlinedFooterBox(endSection: 1);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= 3; i++) rows.Rows.Add(i, $"Order {i}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.LayoutXlsx).Prepare(options).Run();
        Assert.Equal(2, result.PageCount);

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var blue = OfficeColor.FromRgb(90, 121, 165);
        var gray = OfficeColor.FromRgb(238, 238, 238);
        for (int page = 1; page <= 2; page++) {
            var box = Assert.Single(rendered.Render.Drawing(page).Shapes, shape => shape.Shape.StrokeColor == blue);
            Assert.Equal(gray, box.Shape.FillColor);
            Assert.Equal(1d, box.Shape.StrokeWidth);
            Assert.Equal((14d, 77d, 300d, 12d), (box.X, box.Y, box.Shape.Width, box.Shape.Height));
        }

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        rdl.Position = 0;
        var report = XElement.Load(rdl);
        XNamespace r = report.Name.Namespace;
        var footer = Assert.Single(report.Descendants(r + "PageFooter"));
        var style = Assert.Single(footer.Descendants(r + "Style"), style => style.Element(r + "BackgroundColor") is not null);
        Assert.Equal("#EEEEEE", (string?)style.Element(r + "BackgroundColor"));
        var border = style.Element(r + "Border")!;
        Assert.Equal("#5A79A5", (string?)border.Element(r + "Color"));
        Assert.Equal("1pt", (string?)border.Element(r + "Width"));
        Assert.Equal("Solid", (string?)border.Element(r + "Style"));

        using var xlsx = new MemoryStream();
        var conversion = result.SaveAsLayoutXlsx(xlsx, OfficeConversionLossPolicy.Block, default);
        Assert.Equal(2, conversion.Diagnostics.Count(item => item.Code == "REPORT_XLSX_BOX_OUTLINE"));
        xlsx.Position = 0;
        using var archive = new ZipArchive(xlsx, ZipArchiveMode.Read, leaveOpen: true);
        var styles = ReadPart("xl/styles.xml");
        XNamespace x = styles.Name.Namespace;
        var formats = styles.Element(x + "cellXfs")!.Elements(x + "xf").ToArray();
        var fills = styles.Element(x + "fills")!.Elements(x + "fill").ToArray();
        var borders = styles.Element(x + "borders")!.Elements(x + "border").ToArray();
        for (int page = 1; page <= 2; page++) {
            var boxCells = ReadPart($"xl/worksheets/sheet{page}.xml").Descendants(x + "c")
                .Select(cell => formats[(int?)cell.Attribute("s") ?? 0])
                .Where(format => (string?)fills[(int)format.Attribute("fillId")!].Descendants(x + "fgColor").SingleOrDefault()
                    ?.Attribute("rgb") == "FFEEEEEE")
                .Select(format => borders[(int)format.Attribute("borderId")!]).ToArray();
            Assert.Collection(boxCells,
                left => CheckEdges(left, ["bottom", "left", "top"]),
                right => CheckEdges(right, ["bottom", "right", "top"]));
        }

        XElement ReadPart(string path) {
            using var stream = archive.GetEntry(path)!.Open();
            return XElement.Load(stream);
        }

        void CheckEdges(XElement cellBorder, string[] expected) {
            var edges = cellBorder.Elements().Where(edge => edge.Attribute("style") is not null).ToArray();
            Assert.Equal(expected, edges.Select(edge => edge.Name.LocalName).OrderBy(name => name, StringComparer.Ordinal));
            Assert.All(edges, edge => {
                Assert.Equal("thin", (string?)edge.Attribute("style"));
                Assert.Equal("FF5A79A5", (string?)edge.Element(x + "color")?.Attribute("rgb"));
            });
        }
    }

    [Fact]
    public void NativeFooterBoxRejectsAnEndAnchorInAnotherAuthoredSection() {
        var definition = ReadOutlinedFooterBox(endSection: 0);
        _ = definition.Compile(ReportOutputs.TabularXlsx);
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("In-band drawing section reference", error.Message);
    }

    [Fact]
    public void RdlRejectsAnUnrepresentableNativeBoxOutlineBeforeReplacingOutput() {
        var definition = ReadOutlinedFooterBox(endSection: 1, strokeTwips: 4);
        _ = definition.Compile(ReportOutputs.Pdf);
        using var rdl = new MemoryStream();
        rdl.WriteByte(42);
        var error = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(error.Report.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_BOX_OUTLINE");
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());
    }

    private static ReportDefinition ReadOutlinedFooterBox(int endSection, int strokeTwips = 20) {
        byte[] box = [
            .. Record(0x00ac, Record(0x00a9, Record(0x009e, Dword(6000), Dword(240), new byte[8], Name("Footer box"), Dword(-1),
                Record(0x0151), Record(0x0165), Name(string.Empty), new byte[10], [0, 1, 0],
                Enumerable.Repeat(byte.MaxValue, 8).ToArray()), Word(endSection), Word(6080), Word(280), Word(0)), Word(0xffff)),
            .. Record(0x00be, Word(80), Word(40)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, [1, 1, 1, 1, 0, 0, 0, 0, 0, 0], Dword(0x00a5795a), Dword(0x00eeeeee),
                Dword(strokeTwips), [1, 0, 0, 1], Dword(0), Dword(0)), UnsetTextReferences(11)),
            .. Record(0x00ad)
        ];
        byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(
            includePageHeader: false, includeReportFooter: false, pageFooterBackground: box)];
        using var source = BlankSectionReport(contents);
        return CrystalReportImport.LoadReport(source, [], useSavedData: false, 360).Definition;
    }
}
