using System.Data;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string FooterParagraph = "Packages travel by road. Report © today.";

    [Fact]
    public void NativeXiFooterJustifiesWrappedLinesAndKeepsTheFinalLineNatural() {
        using var native = NativeJustifiedFooter();
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        var options = JustifiedFooterRun(rows);
        rows.Rows.Add((short)2, "Second shipment");
        rows.Rows.Add((short)3, "Third shipment");
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.LayoutXlsx).Prepare(options).Run();
        Assert.Equal(2, result.Pages.Count);
        Assert.All(result.Pages, page => {
            var footer = Assert.Single(page.Items.OfType<PlacedReportText>(), text => text.Value == FooterParagraph);
            Assert.Equal(new ReportRectangle(15, 70, 96, 25), footer.Rectangle);
        });

        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        using var pdf = PdfDocument.Load(output.ToArray());
        var words = pdf.Pages[0].GetTextSpans();
        var first = Assert.Single(words, span => span.Text.Trim() == "Packages travel by road.");
        Assert.InRange(first.X, 14.5, 15.5);
        // The extracted advance includes the expanded trailing separator.
        Assert.InRange(first.Advance, 96, 104);
        var last = Assert.Single(words, span => span.Text.Contains("today.", StringComparison.Ordinal));
        Assert.True(last.X + last.Advance < 95, "The final line should retain natural word spacing.");

        using var html = new MemoryStream();
        result.SaveAsFlowHtml(html);
        html.Position = 0;
        var paragraph = Assert.Single(XDocument.Load(html).Descendants("p"), element => element.Value == FooterParagraph);
        Assert.Contains("text-align:justify", (string?)paragraph.Attribute("style"));

        using var workbook = new MemoryStream();
        result.SaveAsLayoutXlsx(workbook, OfficeConversionLossPolicy.Allow, CancellationToken.None);
        workbook.Position = 0;
        using var package = new ZipArchive(workbook, ZipArchiveMode.Read, leaveOpen: true);
        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var strings = WorksheetPart("xl/sharedStrings.xml").Root!.Elements().Select(entry => entry.Value).ToArray();
        var cell = Assert.Single(WorksheetPart("xl/worksheets/sheet1.xml").Descendants(spreadsheet + "c"),
            entry => (string?)entry.Attribute("t") == "s" && strings[(int)entry.Element(spreadsheet + "v")!] == FooterParagraph);
        var styles = WorksheetPart("xl/styles.xml").Root!;
        var style = styles.Element(spreadsheet + "cellXfs")!.Elements().ElementAt((int)cell.Attribute("s")!);
        var alignment = style.Element(spreadsheet + "alignment")!;
        Assert.Equal("justify", (string?)alignment.Attribute("horizontal"));
        Assert.Equal("1", (string?)alignment.Attribute("wrapText"));
        var font = styles.Element(spreadsheet + "fonts")!.Elements().ElementAt((int)style.Attribute("fontId")!);
        Assert.Equal(8d, (double?)font.Element(spreadsheet + "sz")?.Attribute("val"));

        using var editable = new MemoryStream();
        editable.WriteByte(42);
        var strict = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, editable));
        Assert.Contains(strict.Report.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_TEXT_JUSTIFICATION");
        Assert.Contains(strict.Report.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_REPOSITORY_TEXT");
        Assert.Equal(new byte[] { 42 }, editable.ToArray());
        editable.SetLength(0);
        RdlReport.Save(definition, editable, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(editable);
        var ns = document.Root!.Name.Namespace;
        var footerSection = Assert.Single(document.Descendants(ns + "PageFooter"));
        Assert.Equal(FooterParagraph, Assert.Single(footerSection.Descendants(ns + "Value")).Value);
        Assert.Equal("Left", Assert.Single(footerSection.Descendants(ns + "TextAlign")).Value);

        XDocument WorksheetPart(string path) {
            using var stream = package.GetEntry(path)!.Open();
            return XDocument.Load(stream);
        }
    }

    [Fact]
    public void NativeXiFooterThatExceedsItsReservedHeightLeavesTabularOutputAvailable() {
        using var native = NativeJustifiedFooter(height: 200);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        var options = JustifiedFooterRun(rows);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf).Prepare(options).Run());
        Assert.Equal("REPORT_TEXT_GROWTH_LIMIT", failure.Code);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    [Theory]
    [InlineData(2, 0, "Growing text object options")]
    [InlineData(1, 1, "Styled text paragraph runs")]
    public void NativeXiFooterRequiresTheObservedParagraphOptions(byte growthMode, byte paragraphOption, string diagnostic) {
        using var native = NativeJustifiedFooter(growthMode: growthMode, paragraphOption: paragraphOption);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(diagnostic, failure.Message);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static ReportRunOptions JustifiedFooterRun(DataTable rows) {
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "First shipment");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        return options;
    }

    private static MemoryStream NativeJustifiedFooter(int height = 500, byte growthMode = 1, byte paragraphOption = 0) {
        string empty = string.Empty;
        const string reference = "osca:iiop://fixtures.example.test;SCHEMA=\"mor://Crystal Repository/{63b4645b-c36d-4cce-b978-d9664d61f150};VERSION=1\"";
        var utf8 = Encoding.UTF8.GetBytes(FooterParagraph);
        byte[] footer = [
            .. Record(0x00a5, Record(0x009e, Dword(1920), Dword(height), new byte[8], Name("Packing note"),
                Dword(-1), Record(0x0151), Record(0x0165), Name(reference), Dword(1), Dword(0), Dword(1), [0], Dword(-1), Dword(-1)),
                new byte[8], Word(1), Dword(0), Word(0)),
            .. Record(0x00be, Word(100), Word(0)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [1, 6], Word(1), Word(0), Word(1), Name(empty), Name(empty),
                Word(0), Name(empty), [0, 0, 0, growthMode, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1), [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
                UnsetTextReferences(11)),
            .. Record(0x00c0, new byte[12], [4], Word(0), Word(1), [0], Dword(65536), [paragraphOption]),
            .. Record(0x00c2, Dword(utf8.Length + 1), utf8, [0], Dword(0)),
            .. Record(0x0101, Record(0x0100, Dword(0)), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(400), Dword(160)), .. Record(0x0102),
            .. Record(0x00c3), .. Record(0x00c1), .. Record(0x00a6)
        ];
        return BlankSectionReport([.. Record(0x0064, Word(11), new byte[5], Name("Packing report")),
            .. DeclarativeDefinition(includeSavedDataSelection: false),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, pageFooterObject: footer, pageFooterHeight: 500)]);
    }
}
