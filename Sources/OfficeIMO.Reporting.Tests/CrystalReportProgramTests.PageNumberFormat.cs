using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(true, ".", ",", "1.000", "N0", "de-DE")]
    [InlineData(true, ",", ".", "1,000", "N0", "en-US")]
    [InlineData(false, ".", ",", "1000", "F0", null)]
    public void CrystalPageNumberUsesTheAuthoredGroupingInStandaloneAndEmbeddedRuns(bool grouped, string group, string decimalSeparator,
        string afterGrouping, string expectedFormat, string? language) {
        var (definition, fields) = ReadPageNumberFormat(grouped, group, decimalSeparator);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        for (int i = 1; i <= 1000; i++) rows.Rows.Add(i, $"Line {i}");
        var options = new ReportRunOptions { Culture = CultureInfo.GetCultureInfo("fr-FR"), Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(1000, result.Pages.Count);
        CheckFooter(result.Pages[998], 999, "999");
        CheckFooter(result.Pages[999], 1000, afterGrouping);

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(rdl);
        var ns = xml.Root!.Name.Namespace;
        var counters = xml.Descendants(ns + "PageFooter").Descendants(ns + "TextRun")
            .Where(item => item.Element(ns + "Value")?.Value == "=Globals!PageNumber").ToArray();
        Assert.Equal(2, counters.Length);
        Assert.All(counters, counter => {
            var style = counter.Element(ns + "Style")!;
            Assert.Equal(expectedFormat, style.Element(ns + "Format")?.Value);
            Assert.Equal(language, style.Element(ns + "Language")?.Value);
        });

        static void CheckFooter(ReportPage page, int number, string expected) {
            var items = page.Items.OfType<PlacedReportText>().Where(item => item.DependsOnPage).ToArray();
            Assert.Equal(new[] { expected, "Page " + expected }, items.Select(item => item.Value));
            Assert.Equal(number, Assert.IsType<int>(items[0].ScalarValue));
            Assert.Null(items[1].ScalarValue);
        }
    }

    [Fact]
    public void NativeCrystalTenCannotSilentlyIgnoreClippingOnAnEmbeddedPageNumber() {
        var failure = Assert.Throws<ReportException>(() => ReadPageNumberFormat(true, ",", ".", legacyClippedEmbedded: true));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Clipped, signed, or custom zero values", failure.Message, StringComparison.Ordinal);
    }

    private static (ReportDefinition Definition, IReadOnlyList<CrystalDatabaseField> Fields) ReadPageNumberFormat(
        bool grouped, string groupSeparator, string decimalSeparator, bool legacyClippedEmbedded = false) {
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] SectionFormat(byte area) => Record(0x00ff,
            Record(0x00fe, [area], Word(0), Word(0), Word(1), Word(1), new byte[14], Dword(-1),
                new byte[8], Name(string.Empty), new byte[7], Dword(0)), UnsetTextReferences(14));
        byte[] OpenArea(byte area, bool hasBand) => [
            .. Record(0x008a, Dword(0), Word(hasBand ? 1 : 0)), .. Record(0x009c), .. SectionFormat(area)
        ];
        byte[] Formats(bool allowClipping = false) => [
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset), .. Record(0x00f9),
            .. Record(0x00f9, Record(0x00f8, Word(0), [1], Word(grouped ? 1 : 0), Word(1), Word(0),
                [11, 0], Word(0), [0], Name(groupSeparator), Name(decimalSeparator), Name(string.Empty),
                Word(allowClipping ? 1 : 0), new byte[4], Name("<Default Format>"),
                [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]), UnsetTextReferences(14)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5), .. Record(0x00fb), .. Record(0x00eb)
        ];
        byte[] page = Reference("Page Number", 3, 17);
        byte[] standalone = [
            .. Record(0x009f, NativeTextGeometry(1200, 250), page, new byte[6], Word(17), [3]),
            .. NativeTextProperties(true, unset, left: 0, top: 0), .. NativeTextFont(), .. Formats(),
            .. Record(0x00a0)
        ];
        byte[] embedded = [
            .. Record(0x00a5, NativeTextGeometry(2200, 250), new byte[8], Word(1), Dword(0), Word(0)),
            .. NativeTextProperties(true, unset, left: 1400, top: 0, grows: !grouped),
            .. Record(0x00c0, new byte[12], [1], Word(0), Word(2), [0], Dword(65536), [0]),
            .. Record(0x00c2, Name("Page "), Dword(0)), .. NativeTextFont(), .. Record(0x00c3),
            .. Record(0x00c4, page, new byte[11], [17, 3]), .. NativeTextFont(), .. Formats(legacyClippedEmbedded), .. Record(0x00c5),
            .. Record(0x00c1), .. Record(0x00a6)
        ];
        byte[] detail = [
            .. Record(0x00a5, NativeTextGeometry(2200, 250), new byte[8], Word(1), Dword(0), Word(0)),
            .. NativeTextProperties(true, unset, left: 0, top: 0),
            .. Record(0x00c0, new byte[12], [1], Word(0), Word(1), [0], Dword(65536)),
            .. Record(0x00c2, Name("Detail"), Dword(0)), .. NativeTextFont(), .. Record(0x00c3), .. Record(0x00c1), .. Record(0x00a6)
        ];
        byte[] layout = [
            .. Record(0x0066, new byte[3], Dword(200), Dword(200), Dword(200), Dword(200)),
            .. Record(0x018e, Dword(9000), Dword(1600), UnsetTextReferences(4), Word(1)),
            .. Record(0x0084), .. Record(0x009b, [1], Word(0)), .. OpenArea(1, false), .. Record(0x008b),
            .. OpenArea(1, true), .. Record(0x0093, Record(0x008c, Dword(400), Word(0), Word(2))),
            .. Record(0x009d), .. SectionFormat(1), .. standalone, .. embedded, .. Record(0x0094), .. Record(0x008b), .. Record(0x0085),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)), .. OpenArea(4, true),
            .. Record(0x0095, Record(0x008c, Dword(600), Word(0), Word(1))), .. Record(0x009d), .. SectionFormat(4),
            .. detail, .. Record(0x0096), .. Record(0x008b), .. OpenArea(4, false), .. Record(0x008b), .. Record(0x0087)
        ];
        byte[] source = [.. (legacyClippedEmbedded ? Record(0x0064, Word(10), Word(2), new byte[3], Name("Legacy report")) : []),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        return (CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default), fields);
    }
}
