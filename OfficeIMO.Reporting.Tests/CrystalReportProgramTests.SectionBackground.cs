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
    public void CrystalSectionBackgroundFollowsTheSortedSelectedRecordAcrossPages(string? oddColor, int oddRgb, string rdlColor, bool versionEleven) {
        int authoredColor = versionEleven && oddRgb == -1 ? -1 : 0x332211;
        using var native = NativeSectionBackground(oddColor, authoredColor, versionEleven);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Unused", typeof(double));
        rows.Columns.Add("Items.DisplayDate", typeof(DateTime));
        foreach (int day in new[] { 5, 1, 4, 7, 3, 2, 6 }) {
            rows.Rows.Add((short)day, day == 2 ? "Exclude" : "Use", 0d, new DateTime(2026, 12, day));
        }
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        int evenRgb = oddColor is null ? 0x112233 : versionEleven ? 0xc0c0c0 : 0x204060;
        Assert.Collection(output.Pages,
            page => Check(page, [1, 3, 4], [oddRgb, evenRgb, oddRgb]),
            page => Check(page, [5, 6, 7], [evenRgb, oddRgb, evenRgb]));

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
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

    [Fact]
    public void CrystalXiSectionBackgroundRejectsAnUnverifiedRecordNumberOrdinal() {
        using var native = NativeSectionBackground("DefaultAttribute", -1, versionEleven: true, ordinal: 13);
        var failure = Assert.Throws<ReportException>(() => {
            var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
            definition.Compile(ReportOutputs.Pdf);
        });
        Assert.Contains("section background record number", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    private static MemoryStream NativeSectionBackground(string? oddColor, int authoredColor, bool versionEleven, int? ordinal = null) {
        string evenColor = versionEleven ? "crSilver" : "Color(32,64,96)";
        byte[] condition = oddColor is null
            ? PrintCondition("Section_Back_Color", 2, "// leave the authored color in place", [])
            : PrintCondition("Section_Back_Color", 2, $"If (RecordNumber Mod 2 = 0) Then {evenColor} Else {oddColor}",
                [Reference("Record Number", 3, ordinal ?? (versionEleven ? 8 : 13))], versionEleven ? [5] : [5, 15]);
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Label} = \"Use\"",
            dependency: Reference("Items.Label", 0, 1), flags: flags);
        byte[] layout = ConditionalDetailLayout(-1, -1, sectionColorSlot: 7, sectionColorRef: authoredColor, pageHeight: 2220,
            compactSection: versionEleven);
        return BlankSectionReport([.. versionEleven ? Record(0x0064, Word(11), new byte[5], Name("Conditional detail")) : [],
            .. DeclarativeDefinition(extraFormulas: condition, recordSelection: selection, includeSavedDataSelection: !versionEleven,
                extraFields: [.. Field("Unused", CrystalSavedFieldType.Number), .. Field("DisplayDate", CrystalSavedFieldType.DateTime)]),
            .. Sort("Items.DisplayDate", 3), .. Sort("Items.Unused", 2), .. layout]);
    }
}
