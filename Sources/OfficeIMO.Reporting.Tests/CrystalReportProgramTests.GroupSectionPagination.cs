using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CrystalRdlKeepsThePrinterAllowanceWithinTheAuthoredPaperWidth() {
        var definition = ReadGroupSectionPagination(restart: false, groupPageBreak: false);
        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_PRINTER_MARGIN"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        var report = XDocument.Load(output).Root!;
        XNamespace ns = report.Name.Namespace;
        var section = Assert.Single(report.Descendants(ns + "ReportSection"));
        var page = section.Element(ns + "Page")!;
        Assert.Equal("594.95pt", page.Element(ns + "PageWidth")!.Value);
        Assert.Equal("36pt", page.Element(ns + "LeftMargin")!.Value);
        Assert.Equal("35.6pt", page.Element(ns + "RightMargin")!.Value);
        Assert.Equal("523.35pt", section.Element(ns + "Width")!.Value);
        var fill = Assert.Single(section.Descendants(ns + "Rectangle"), box => box.Element(ns + "Style")?
            .Element(ns + "BackgroundColor")?.Value.Equals("#5F3A1F", StringComparison.OrdinalIgnoreCase) == true);
        Assert.Equal("0pt", fill.Element(ns + "Left")!.Value);
        Assert.Equal("523.35pt", fill.Element(ns + "Width")!.Value);
    }

    [Theory]
    [InlineData(true, "1,2,1,2,1")]
    [InlineData(false, "1,2,3,4,5")]
    public void CrystalGroupSectionStartsANewPageAndRestartsOnlyTheFollowingPage(bool restart, string footerNumbers) {
        var definition = ReadGroupSectionPagination(restart);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        foreach (string key in new[] { "Zulu", "Alpha", "Alpha", "Middle", "Alpha" }) rows.Rows.Add(key);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        var plan = definition.Compile(ReportOutputs.Pdf);
        var output = plan.Prepare(options).Run();
        string[] numbers = footerNumbers.Split(',');
        const string pageHeading = "Account's \"name\"";
        Assert.Collection(output.Pages,
            page => Assert.Equal(new[] { "Regional register", pageHeading, numbers[0] }, Text(page)),
            page => Assert.Equal(new[] { pageHeading, "Alpha", "Alpha", "Alpha", numbers[1] }, Text(page)),
            page => Assert.Equal(new[] { pageHeading, "Alpha", numbers[2] }, Text(page)),
            page => Assert.Equal(new[] { pageHeading, "Middle", "Middle", numbers[3] }, Text(page)),
            page => Assert.Equal(new[] { pageHeading, "Zulu", "Zulu", numbers[4] }, Text(page)));
        Assert.All(new[] { 1, 3, 4 }, index => {
            var box = Assert.Single(output.Pages[index].Items.OfType<PlacedReportFilledBox>());
            Assert.Equal(0x5f3a1f, box.FillRgb);
            Assert.Equal(new ReportRectangle(36, 75, 523.35, 15), box.Rectangle);
        });
        foreach (int index in new[] { 0, 2 }) Assert.Empty(output.Pages[index].Items.OfType<PlacedReportFilledBox>());

        using var emptyRows = rows.Clone();
        options.SetData("Records", emptyRows);
        var empty = Assert.Single(plan.Prepare(options).Run().Pages);
        Assert.Equal(new[] { "Regional register", pageHeading, "1" }, Text(empty));

        using var rdl = new MemoryStream();
        rdl.WriteByte(42);
        var error = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(error.Report.Diagnostics, item =>
            item.Code == "RDL_EXPORT_CRYSTAL_LAYOUT" && item.Message.Contains("section-level page break"));
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    [Fact]
    public void StandaloneDefaultFormKeepsA4RoundingWithinThePhysicalPage() {
        var definition = ReadGroupSectionPagination(false, standalone: true, groupPageBreak: false);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("A");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        Assert.Equal(594.95, page.Width);
        var box = Assert.Single(page.Items.OfType<PlacedReportFilledBox>());
        Assert.Equal(523.35, box.Rectangle.Width);
        Assert.Contains("In-band drawing printable width", Assert.Throws<ReportException>(() =>
            ReadGroupSectionPagination(false, boxWidth: 10468, standalone: true)).Message);
        Assert.Contains("In-band drawing printable width", Assert.Throws<ReportException>(() =>
            ReadGroupSectionPagination(false, setupOption: 3, standalone: true)).Message);
    }

    [Theory]
    [InlineData(10468, 2, "crPaperSizeDefault", 4, "In-band drawing printable width")]
    [InlineData(10467, 1, "crPaperSizeDefault", 4, "In-band drawing section reference")]
    [InlineData(10467, 2, "A4", 4, "Device-specific printer layout")]
    [InlineData(10467, 2, "crPaperSizeDefault", 3, "Printer page setup options")]
    public void CrystalGroupSectionRejectsAnUnverifiedDrawingOrPrinterProfile(
        int boxWidth, int boxEndSection, string formName, int setupOption, string reason) {
        var error = Assert.Throws<ReportException>(() => ReadGroupSectionPagination(true, boxWidth, boxEndSection, formName, setupOption));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains(reason, error.Message);
    }

    private static ReportDefinition ReadGroupSectionPagination(bool restart, int boxWidth = 10467, int boxEndSection = 2,
        string formName = "crPaperSizeDefault", int setupOption = 4, bool groupPageBreak = true, bool standalone = false) {
        byte[] source = Definition(standalone ? Record(0x0064, Word(14), new byte[3]) : []);
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 0, limits, default);
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] PrintableField(string name, byte pool, int ordinal, bool pageNumber = false) => [
            .. Record(0x009f, NativeTextGeometry(2200, 250), Reference(name, pool, ordinal), new byte[6], Word(ordinal), [pool]),
            .. NativeTextProperties(true, unset, left: 0, top: 0), .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset), .. Record(0x00f9),
            .. (pageNumber ? Record(0x00f9, Record(0x00f8, Word(0), [1], Word(0), Word(1), Word(0),
                [11, 0], Word(0), [0], Name(","), Name("."), Name(string.Empty), new byte[6], Name("<Default Format>"),
                [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]), UnsetTextReferences(14)) : Record(0x00f9)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00a0)
        ];
        byte[] BandFormat(byte kind, bool header, bool section, bool before = false) => Record(0x00ff,
            Record(0x00fe, [kind], Word(header ? 1 : 0), Word(section ? 1 : 0), Word(1), Word(1),
                Word(before ? 1 : 0), Word(0), Word(section ? 1 : 0), Word(0), Word(before && restart ? 1 : 0), Word(0), Word(0),
                Dword(-1), kind == 3 ? [0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, .. new byte[14]]
                    : [.. new byte[8], .. Name(string.Empty), .. new byte[11]]), UnsetTextReferences(14));
        byte[] Area(byte kind, bool header, ushort tag = 0, int height = 0, bool before = false, params byte[][] items) {
            byte[] band = tag == 0 ? [] : [
                .. Record(tag, Record(0x008c, Dword(height), Word(0), Word(items.Length))),
                .. Record(0x009d), .. BandFormat(kind, header, true, before), .. items.SelectMany(item => item),
                .. Record((ushort)(tag + 1))
            ];
            return [.. Record(0x008a, Dword(0), Word(tag == 0 ? 0 : 1)), .. Record(0x009c), .. BandFormat(kind, header, false),
                .. band, .. Record(0x008b)];
        }
        byte[] printerSetup = [
            0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 1, 0, 0, 0, 0, 0, (byte)setupOption, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 1, 0, 0, 0, 0, 0, 100, 0, 0, 0, 0, 0, 1, 0, 1,
            0, 0, 0, 0, 57, 81, 7, 0, 0, 0, 0, 0, 1, 0, 0, 0,
            0, 0, 249, 101, 7, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 1, 0,
            1, 0, 1, 0, 0, 0, 0
        ];
        byte[] layout = [
            .. Record(0x0066, new byte[3], Dword(720), Dword(720), Dword(720), Dword(720), printerSetup),
            .. standalone ? Array.Empty<byte>() : [.. Record(0x0005, Word(1)), .. Record(0x0007, Dword(0x11203), Word(1), Word(9),
                Word(15), Word(0), Name(formName)), .. Record(0x0006)],
            .. Record(0x0082), .. Record(0x009b, [2], Word(0)),
            .. Area(2, true, 0x008d, 400, false, PrintableField("@Title", 1, 0)), .. Area(2, false), .. Record(0x0083),
            .. Record(0x0084), .. Record(0x009b, [1], Word(0)),
            .. Area(1, true, 0x0091, 400, false, PrintableField("@Caption", 1, 2)),
            .. Area(1, false, 0x0093, 400, false, PrintableField("Page Number", 3, 17, pageNumber: true)), .. Record(0x0085),
            .. Record(0x0088, [0, 0, 0, 0, 0, 0, 0, 0, 57, 81, 7, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255]),
            .. Record(0x009b, [3], Word(0)),
            .. Area(3, true, 0x0097, 720, groupPageBreak, GroupSectionBox(boxWidth, boxEndSection), PrintableField(GroupField, 0, 0)),
            .. Area(3, false), .. Group(1), .. Record(0x00e6), .. Record(0x0089),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)),
            .. Area(4, true, 0x0095, 5000, false, PrintableField(GroupField, 0, 0)), .. Area(4, false), .. Record(0x0087),
            .. Record(0x018e, Dword(11899), Dword(16838), UnsetTextReferences(4), Word(1))
        ];
        return CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default);
    }

    private static byte[] GroupSectionBox(int width, int section, int topOffset = 380) => [
        .. Record(0x00ac, Record(0x00a9, Record(0x009e, Dword(width), Dword(300), new byte[8], Name("Heading fill"), Dword(-1),
            Record(0x0151), Record(0x0165), Name(string.Empty), new byte[10], [0, 1, 0], Enumerable.Repeat(byte.MaxValue, 8).ToArray()),
            Word(section), Word(width), Word(topOffset + 300), Word(0)), Word(0xffff)),
        .. Record(0x00be, Word(0), Word(topOffset)),
        .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
            Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1],
            Name("Fit to box")), UnsetTextReferences(14)),
        .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(unchecked((int)0xff1f3a5f)), Dword(20),
            [1, 0, 0, 1], Word(0), Word(0), Dword(0)), UnsetTextReferences(11)), .. Record(0x00ad)
    ];
}
