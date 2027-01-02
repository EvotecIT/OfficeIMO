using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData("crWhite", 0xffffff, "=If(RowNumber(Nothing) Mod 2 = 0, \"#204060\", \"#FFFFFF\")", false)]
    [InlineData("crNoColor", -1, "=If(RowNumber(Nothing) Mod 2 = 0, \"#204060\", Nothing)", false)]
    [InlineData(null, 0x112233, "#112233", false)]
    [InlineData("DefaultAttribute", 0x112233, "=If(RowNumber(Nothing) Mod 2 = 0, \"#C0C0C0\", \"#112233\")", true)]
    [InlineData("DefaultAttribute", -1, "=If(RowNumber(Nothing) Mod 2 = 0, \"#C0C0C0\", Nothing)", true)]
    [InlineData("crWhite", 0xffffff, "=If(RowNumber(Nothing) Mod 2 = 0, \"#204060\", \"#FFFFFF\")", false, true)]
    public void CrystalSectionBackgroundFollowsTheSortedSelectedRecordAcrossPages(string? oddColor, int oddRgb, string rdlColor,
        bool versionEleven, bool compactFlags = false) {
        int authoredColor = versionEleven && oddRgb == -1 ? -1 : 0x332211;
        using var native = NativeSectionBackground(oddColor, authoredColor, versionEleven, compactFlags: compactFlags);
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Unused", typeof(double));
        rows.Columns.Add("Items.DisplayDate", typeof(DateTime));
        foreach (int day in new[] { 5, 1, 4, 7, 3, 2, 6 }) {
            rows.Rows.Add((short)day, day == 2 ? "Exclude" : "Use", 0d, new DateTime(2026, 12, day));
        }
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        int evenRgb = oddColor is null ? 0x112233 : versionEleven ? 0xc0c0c0 : 0x204060;
        Assert.Collection(output.Pages,
            page => Check(page, [1, 3, 4], [oddRgb, evenRgb, oddRgb]),
            page => Check(page, [5, 6, 7], [evenRgb, oddRgb, evenRgb]));

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        var xml = XDocument.Load(rdl);
        var ns = xml.Root!.Name.Namespace;
        var band = Assert.Single(xml.Descendants(ns + "CellContents")).Element(ns + "Rectangle");
        Assert.Equal(rdlColor, band?.Element(ns + "Style")?.Element(ns + "BackgroundColor")?.Value);

        static void Check(ReportPage page, int[] days, int[] colors) {
            int item = 0;
            for (int row = 0; row < days.Length; row++) {
                if (colors[row] >= 0) {
                    var box = Assert.IsType<PlacedReportFilledBox>(page.Items[item++]);
                    Assert.Equal(colors[row], box.FillRgb);
                    Assert.Equal(new ReportRectangle(18, 18 + row * 25, 414, 25), box.Rectangle);
                }
                var text = Assert.IsType<PlacedReportText>(page.Items[item++]);
                Assert.Equal(new DateTime(2026, 12, days[row]), Assert.IsType<DateTime>(text.ScalarValue));
            }
            Assert.Equal(item, page.Items.Count);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SectionColorReadsThePlacedCounterOnceAcrossPages(bool placeCounter) {
        var formula = PrintCondition("Section_Back_Color", 2,
            "WhilePrintingRecords; If ({@Counter} Mod 2 <> 0) Then crNoColor Else crSilver",
            [Reference("@Counter", 1, 5)], [5]);
        using var source = BlankSectionReport([.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(extraFormulas: formula, extraFields:
                [.. Field("Unused", CrystalSavedFieldType.Number), .. Field("DisplayDate", CrystalSavedFieldType.DateTime)]),
            .. Sort("Items.DisplayDate", 3), .. Sort("Items.Unused", 2),
            .. ConditionalDetailLayout(-1, -1, sectionColorSlot: 7, pageHeight: 2220,
                detailObject: placeCounter ? PrintCounterObject(false) : null)]);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 200);
        if (!placeCounter) {
            var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
            Assert.Contains("Missing visible print-time counter", failure.Message);
            return;
        }
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Unused", typeof(double));
        rows.Columns.Add("Items.DisplayDate", typeof(DateTime));
        for (short i = 0; i < 5; i++) rows.Rows.Add(i, "Label", 0d, new DateTime(2026, 9, 1));
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var pages = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages;
        Assert.Equal(2, pages.Count);
        Assert.Equal(new[] { "1", "2", "3", "4", "5" }, pages.SelectMany(p => p.Items.OfType<PlacedReportText>()).Select(x => x.Value));
        Assert.Equal(43, Assert.Single(pages[0].Items.OfType<PlacedReportFilledBox>()).Rectangle.Top);
        Assert.Equal(18, Assert.Single(pages[1].Items.OfType<PlacedReportFilledBox>()).Rectangle.Top);
    }

    [Theory]
    [InlineData("Local NumberVar n := RecordNumber; Color(n, n * 20, 255 - n)", false)]
    [InlineData("Dim n As Number\nn = RecordNumber\nFormula = RGB(n, n * 20, 255 - n)", true)]
    public void SectionColorProgramsCreateRgbFillsWithoutReplacingTheRawDate(string source, bool basic) {
        using var native = NativeSectionBackground(null, -1, false, compactFlags: true, source: source, basic: basic);
        var report = CrystalReport.Load(native);
        using var rows = report.CreateDataTable("Records");
        var first = new DateTime(2026, 12, 4);
        rows.Rows.Add((short)7, "Use", 0d, first.AddDays(1));
        rows.Rows.Add((short)3, "Use", 0d, first);
        var data = new ReportData { Tables = { ["Records"] = rows } };
        data.Parameters.Set("LanguageCode", 11d);
        var page = Assert.Single(report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Fail).Prepare(data).Run().Pages);
        Assert.Equal(new int?[] { 0x0114fe, 0x0228fd }, page.Items.OfType<PlacedReportFilledBox>().Select(x => x.FillRgb));
        Assert.Equal(new[] { first, first.AddDays(1) },
            page.Items.OfType<PlacedReportText>().Select(x => Assert.IsType<DateTime>(x.ScalarValue)));

        using var rdl = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report));
        Assert.Contains(error.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_LAYOUT");
    }

    [Fact]
    public void CrystalXiSectionBackgroundRejectsAnUnverifiedRecordNumberOrdinal() {
        using var native = NativeSectionBackground("DefaultAttribute", -1, versionEleven: true, ordinal: 13);
        var failure = Assert.Throws<ReportException>(() => {
            var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
            definition.Compile(ReportOutputs.Pdf);
        });
        Assert.Contains("section background record number", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("crWhite", 0xffffff)]
    [InlineData("crNoColor", null)]
    public void NativeSectionBackgroundUsesTheBoundBooleanAndTheAuthoredNullFallback(string other, int? otherRgb) {
        using var native = NativeCalculatedSectionBackground("RGB(255,220,220)", other);
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.DueDate", typeof(DateTime));
        rows.Columns.Add("Items.DisplayDate", typeof(DateTime));
        rows.Rows.Add(7, "Matches", new DateTime(2026, 12, 4), new DateTime(2026, 12, 8));
        rows.Rows.Add(0, "Different", new DateTime(2026, 12, 5), new DateTime(2026, 12, 9));
        rows.Rows.Add(DBNull.Value, "Missing", new DateTime(2026, 12, 6), new DateTime(2026, 12, 10));
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var items = Assert.Single(result.Pages).Items;
        var captions = items.OfType<PlacedReportText>().ToArray();
        var colors = items.OfType<PlacedReportFilledBox>().ToDictionary(box => box.Rectangle.Top, box => box.FillRgb);
        Assert.Equal(0xffdcdc, colors[captions[0].Rectangle.Top]);
        if (otherRgb is int rgb) Assert.Equal(rgb, colors[captions[1].Rectangle.Top]);
        else Assert.DoesNotContain(captions[1].Rectangle.Top, colors.Keys);
        Assert.Equal(0x112233, colors[captions[2].Rectangle.Top]);

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        var xml = XDocument.Load(rdl);
        XNamespace ns = xml.Root!.Name.Namespace;
        string background = Assert.Single(xml.Descendants(ns + "BackgroundColor")).Value;
        Assert.Contains("Fields!Items_Code.Value", background);
        Assert.Contains("#FFDCDC", background);
        Assert.Contains(otherRgb.HasValue ? "#FFFFFF" : ", Nothing)", background);
        Assert.Contains("#112233", background);
    }

    [Fact]
    public void NativeSectionBackgroundRejectsAnRgbComponentOutsideItsByteRange() {
        using var native = NativeCalculatedSectionBackground("RGB(256,0,0)", "crWhite");
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        Assert.Equal(ReportOutputs.ExcelData, definition.Compile(ReportOutputs.ExcelData).Outputs);
        Assert.Contains("component must be between 0 and 255", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Message);
    }

    private static MemoryStream NativeCalculatedSectionBackground(string positive, string negative) {
        byte[] formulas = [.. FieldBooleanFormula("Matches", "{Items.Code} = 7", [Reference("Items.Code", 0, 0)]),
            .. PrintCondition("Section_Back_Color", 2, $"if {{@Matches}} then {positive} else {negative}", [Reference("@Matches", 1, 7)], 1)];
        byte[] layout = ConditionalDetailLayout(-1, -1, sectionColorSlot: 8, sectionColorRef: 0x332211, pageHeight: 6000);
        return BlankSectionReport([.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: formulas,
                extraFields: [.. Field("DueDate", CrystalSavedFieldType.DateTime), .. Field("DisplayDate", CrystalSavedFieldType.DateTime)]),
            .. Sort("Items.DueDate", 2), .. layout]);
    }

    private static MemoryStream NativeSectionBackground(string? oddColor, int authoredColor, bool versionEleven, int? ordinal = null,
        bool compactFlags = false, string? source = null, bool basic = false) {
        string evenColor = versionEleven ? "crSilver" : "Color(32,64,96)";
        byte[] condition = source is null && oddColor is null
            ? PrintCondition("Section_Back_Color", 2, "// leave the authored color in place", [])
            : PrintCondition("Section_Back_Color", 2, source ?? $"If (RecordNumber Mod 2 = 0) Then {evenColor} Else {oddColor}",
                [Reference("Record Number", 3, ordinal ?? (versionEleven ? 8 : 13))],
                basic ? [5, 14] : versionEleven || compactFlags ? [5] : [5, 15]);
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Label} = \"Use\"",
            dependency: Reference("Items.Label", 0, 1), flags: flags);
        byte[] layout = ConditionalDetailLayout(-1, -1, sectionColorSlot: 7, sectionColorRef: authoredColor, pageHeight: 2220,
            compactSection: versionEleven);
        return BlankSectionReport([.. compactFlags ? Record(0x0064, Word(14), new byte[3]) : [],
            .. versionEleven ? Record(0x0064, Word(11), new byte[5], Name("Conditional detail")) : [],
            .. DeclarativeDefinition(extraFormulas: condition, recordSelection: selection, includeSavedDataSelection: !versionEleven,
                extraFields: [.. Field("Unused", CrystalSavedFieldType.Number), .. Field("DisplayDate", CrystalSavedFieldType.DateTime)]),
            .. Sort("Items.DisplayDate", 3), .. Sort("Items.Unused", 2), .. layout]);
    }
}
