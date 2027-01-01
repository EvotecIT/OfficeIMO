using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void HighlightsUseTheFirstMatchingNumericBoundaryAndItsOriginalBackground() {
        using var source = HighlightedDetail();
        var definition = CrystalReport.ReadDefinition(source);
        Assert.True(definition.IsComplete);
        var field = Assert.Single(definition.Sections.SelectMany(section => section.Objects), item => item.Field == "Items.Code");
        Assert.Equal(new (string, decimal, int, int?)[] {
            ("<=", 0, 0xff0000, null), (">=", 10, 0x008000, 0xffff00), (">=", 0, 0x0000ff, 0xffffff)
        }, field.Highlights);

        source.Position = 0;
        var report = CrystalReport.Load(source);
        using var rows = report.CreateDataTable("Records");
        foreach (var value in new object[] { 0d, 10d, 9.999999999999998d, DBNull.Value }) rows.Rows.Add(value, "A");
        var data = new ReportData { Culture = CultureInfo.InvariantCulture, Tables = { ["Records"] = rows } };
        data.Parameters.Set("LanguageCode", 11d);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(data).Run();
        Assert.Equal(new (int?, int?)[] { (0xff0000, null), (0x008000, 0xffff00), (0x0000ff, 0xffffff), (0, null) },
            result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
                .Select(text => (text.Appearance.TextRgb, text.Appearance.BackgroundRgb)));
    }

    [Fact]
    public void UnknownHighlightComparisonLeavesTheDefinitionPartialAndBlocksPrinting() {
        using var source = HighlightedDetail(unknownComparison: true);
        Assert.False(CrystalReport.ReadDefinition(source).IsComplete);
        source.Position = 0;
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", CrystalReport.Load(source).PrintDiagnostic?.Code);
    }

    private static MemoryStream HighlightedDetail(bool unknownComparison = false) {
        static byte[] Rule(byte comparison, string amount, int text, int fill) =>
            Record(0x00bf, [comparison], Name(amount), Name("0.00"), [0], Dword(text), Dword(fill), [0]);
        byte[] field = [
            .. Record(0x009f, NativeTextGeometry(2100, 250), Reference("Items.Code", 0, 0), Word(3), Word(3), Word(0), Word(0), [0]),
            .. NativeTextProperties(true, Reference(string.Empty, 0, 0xffff), 0, 0), .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), UnsetTextReferences(1)), .. Record(0x00f9),
            .. Record(0x00f9, Record(0x00f8, Word(0), [1], Word(1), Word(1), Word(2), [9, 0],
                Word(0), [0], Name(","), Name("."), Name(""), new byte[6], Name("<Default Format>")), UnsetTextReferences(14)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Rule(3, "0.00", 0x0000ff, 0x02000000),
            .. Rule(unknownComparison ? (byte)99 : (byte)5, "10.00", 0x008000, 0x00ffff),
            .. Rule(5, "0.00", 0xff0000, 0xffffff), .. Record(0x00a0)
        ];
        return BlankSectionReport([.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, detailObject: field, pageHeight: 2300)]);
    }
}
