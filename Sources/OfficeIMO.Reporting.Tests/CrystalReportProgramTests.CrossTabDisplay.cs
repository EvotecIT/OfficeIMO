using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CrossTabDisplaysAddressTheFullSelectedGridAcrossPageBreaks(bool basic) {
        const string expression = "ToText(CurrentColumnIndex,0,'') & ':' & ToText(CurrentFieldValue,0,'')"
            + " & '/' & ToText(GetTotalValueFor('Orders.Product'),0,'')";
        const string program = "Dim col As Number\ncol = CurrentColumnIndex\n"
            + "Formula = CStr(col,0,\"\") & \":\" & CStr(CurrentFieldValue,0,\"\")"
            + " & \"/\" & CStr(GetTotalValueFor(\"Orders.Product\"),0,\"\")";
        using var input = MonthlyGridReport(basic ? program : expression, basic: basic);
        var report = CrystalReport.Load(input);
        using var rows = report.CreateDataTable("Records");
        for (int i = 1; i <= 3; i++) rows.Rows.Add("A", new DateTime(2024, i, 9), (double)i, "Canada");
        rows.Rows.Add("B", new DateTime(2024, 1, 1), 99d, "USA");

        var result = report.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive, OfficeLossPolicy.Fail)
            .Prepare(new ReportData(rows)).Run();
        Assert.Equal(2, result.Pages.Count);
        var values = result.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>())
            .Where(item => item.ScalarValue is double).ToArray();
        Assert.Equal(new[] { "0:1/6", "1:2/6", "2:3/6", "0:1/6", "1:2/6", "2:3/6", "3:6/6", "3:6/6" },
            values.Select(item => item.Value));
        Assert.Equal(new[] { 1d, 2d, 3d, 1d, 2d, 3d, 6d, 6d }, values.Select(item => Assert.IsType<double>(item.ScalarValue)));
        Assert.All(values, item => Assert.True(item.HasDisplayOverride));

        using var editable = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, editable, OfficeLossPolicy.Report));
        Assert.Equal("RDL_EXPORT_CRYSTAL_CROSS_TAB_DISPLAY", Assert.IsType<ReportException>(error.InnerException).Code);
    }

    [Fact]
    public void CrossTabRejectsANameFromTheWrongAxisAndAnUnboundGroup() {
        const string formula = "ToText(GetRowPathIndexOf('A'),0,'') & ToText(CurrentFieldValue,0,'')";
        using var malformed = MonthlyGridReport(formula, rowName: "Orders.Product");
        using var unknown = MonthlyGridReport("GridLabelAt('Orders.Unknown',1) & ToText(CurrentFieldValue,0,'')");
        foreach (var source in new[] { malformed, unknown }) {
            var report = CrystalReport.Load(source);
            var error = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Fail));
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        }
    }

    [Fact]
    public void CrossTabInspectionPreservesCellStylesAndLabelChangesWithoutEvaluatingTheFormula() {
        const string expression = "GridLabelAt('Orders.Unknown',1) & ToText(CurrentFieldValue,0,'')";
        using var source = MonthlyGridReport(expression);
        using var changed = MonthlyGridReport(expression, total: "All");
        var definition = CrystalReport.ReadDefinition(source);
        var grid = Assert.Single(definition.Sections.SelectMany(s => s.Objects), item => item.Kind == CrystalObjectKind.CrossTab);
        Assert.True(definition.IsComplete);
        Assert.Equal((1420, 570, false), grid.CrossTabLayout);
        Assert.Equal(10, grid.CrossTabCells.Count);
        var detail = Assert.Single(grid.CrossTabCells, cell => cell.RowLevel == 1 && cell.ColumnLevel == 1).Content;
        Assert.Equal("Sum of Orders.Amount", detail.Field);
        Assert.Equal("Arial", Assert.Single(detail.Runs).FontName);
        Assert.Equal(("DisplayString", "@Display_String"), Assert.Single(detail.Conditions));
        var differences = definition.Compare(CrystalReport.ReadDefinition(changed));
        Assert.Equal(4, differences.Count);
        Assert.All(differences, change => {
            Assert.Equal("Text", change.Property);
            Assert.Contains("/CrossTabCells[", change.Location);
        });
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void IncompleteCrossTabStyleLeavesAReadableCellAndAnUnresolvedDifference(bool missingFontEnd) {
        const string expression = "ToText(CurrentFieldValue)";
        using var source = MonthlyGridReport(expression);
        using var damaged = MonthlyGridReport(expression, omitFontEnd: missingFontEnd, omitNumberConditions: !missingFontEnd);
        var original = CrystalReport.ReadDefinition(source);
        var partial = CrystalReport.ReadDefinition(damaged);
        Assert.True(original.IsComplete);
        Assert.False(partial.IsComplete);
        var grid = Assert.Single(partial.Sections.SelectMany(s => s.Objects), item => item.Kind == CrystalObjectKind.CrossTab);
        Assert.Equal("Row #1 Name", grid.CrossTabCells[0].Content.Field);
        Assert.Equal("Sum of Orders.Amount", grid.CrossTabCells[9].Content.Field);
        Assert.Contains(original.Compare(partial), change => change.Kind == CrystalChangeKind.Unresolved);
    }

    private static MemoryStream MonthlyGridReport(string caption, string rowName = "Orders.Region", string total = "Total",
        bool omitFontEnd = false, bool omitNumberConditions = false, bool basic = false) {
        byte[] flags = new byte[18];
        flags[1] = flags[15] = 1;
        if (basic) flags[14] = 1;
        var display = Record(0x0077, Record(0x0076, Record(0x0071, Name("Display_String"), [11, 0, 140, 0, 0, 0, 1, 0, 0, 0, 1, 24]),
            Word(0), FormulaSource(caption), [6, 23], flags), new byte[4]);
        var content = CrystalCrossTabBindingTests.PlacedMonthlyDefinition(display, Place);
        return new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(content))]));

        byte[] Place(byte[] axes) {
            byte[] matrix = [
                .. Record(0x00b9, Record(0x00b8, NativeTextGeometry(5100, 1610), [0, 1, 0, 1, 0, 0, 0, 0, 0, 0],
                    Word(570), Word(0), Word(1420), Word(100), Word(0), Word(0x4200),
                    [1, 0, 0, 0, 0, 0, 0, 0, 2, 0, 2, 0, 4], Word(0), Word(0), [0, 0, 0, 0, 2, 208], Dword(0), [0, 180, 0, 0]),
                    new byte[4], Enumerable.Repeat(byte.MaxValue, 8).ToArray(), new byte[15], [1, 0, 0, 0]),
                .. Paint(100, 0, grows: true), .. Record(0x0143, Word(20)),
                .. Enumerable.Range(0, 20).SelectMany(n => Record(0x0145, [0, 0, 0, 0, 1, 0, 0, 0, 0, 0, n >= 16 ? (byte)0 : (byte)1])),
                .. Record(0x0144), .. axes,
                .. FieldCell("Row #1 Name", 4, 0, 100, 570, 1420, 520, omitFontEnd),
                .. FieldCell("Column #1 Name", 4, 1, 1520, 0, 1840, 570),
                .. Label(3360, 0, 1840, 570), .. Label(100, 1090, 1420, 520), .. Label(1520, 570, 200, 520), .. Label(1520, 570, 1840, 200),
                .. Value(0, 0, omitNumberConditions), .. Value(0, 1), .. Value(1, 0), .. Value(1, 1),
                .. Axis(false, ""), .. Axis(false, "Orders.Product"), .. Axis(true, ""), .. Axis(true, rowName), .. Record(0x00ba)
            ];
            return RecordScopedPageLayout(detailHeight: 100, detailObject: [], reportFooterObject: [], pageHeaderObject: [],
                pageFooterObject: [], pageHeight: 5700, headerHeight: 120, reportFooterHeight: 140, pageFooterHeight: 120,
                reportHeaderBands: [(1640, matrix, false)]);
        }

        static byte[] Paint(int x, int y, bool grows = false, bool summary = false) => [
            .. Record(0x00be, Word(x), Word(y)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), Word(0), Word(grows ? 1 : 0), Name(""), Name(""), Word(0), Name(""),
                [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0], Dword(1), Dword(1), Name("Fit to box")),
                UnsetTextReferences(10), summary ? Reference("@Display_String", 1, 2) : UnsetTextReferences(1), UnsetTextReferences(3)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1), [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11))
        ];

        static IEnumerable<byte> CellFont(bool omitEnd) {
            var font = NativeTextFont();
            return omitEnd ? font.Take(font.Length - Record(0x0102).Length) : font;
        }

        static byte[] FieldCell(string name, byte pool, int ordinal, int x, int y, int width, int height,
            bool omitEnd = false, bool omitConditions = false) => [
            .. Record(0x00a1, Record(0x009f, NativeTextGeometry(width - 200, height - 200), Reference(name, pool, ordinal),
                new byte[6], Word(ordinal), [pool])),
            .. Paint(x + 100, y + 100, summary: pool == 2),
            .. CellFont(omitEnd), .. Record(0x00ea),
            .. Record(0x00f1, Record(0x00f0, Word(0)), UnsetTextReferences(1)), .. Record(0x00f9),
            .. pool == 2 ? Record(0x00f9, Record(0x00f8, Word(0), [1], Word(0), Word(1), Word(2), [9, 0], Word(0), [0], Name(","), Name("."),
                Name(""), Word(0), new byte[4], Name("<Default Format>")), omitConditions ? [] : UnsetTextReferences(14)) : Record(0x00f9),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00a2)
        ];

        byte[] Label(int x, int y, int width, int height) => [
            .. Record(0x00a7, Record(0x00a5, NativeTextGeometry(width - 200, height - 200), new byte[9], [1], new byte[6])),
            .. Paint(x + 100, y + 100),
            .. Record(0x00c0, new byte[12], [1], Word(0), Word(1), [0], Dword(65536), [0]),
            .. InlineLiteralRun(total), .. Record(0x00c1), .. Record(0x00a8)
        ];

        static byte[] Value(int row, int column, bool omitConditions = false) {
            int x = column == 1 ? 1520 : 3360;
            int y = row == 1 ? 570 : 1090;
            return [
                .. Record(0x00d7, Record(0x00d6, Dword(100), Dword(100), Word(x), Word(y), Word(1840), Word(520), Word(row), Word(column))),
                .. Record(0x00db, [0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 1, 0]),
                .. FieldCell("Sum of Orders.Amount", 2, 0, x, y, 1840, 520, omitConditions: omitConditions), .. Record(0x00dc)
            ];
        }

        static byte[] Axis(bool rows, string name) {
            byte role = (byte)(name.Length == 0 ? 0 : 1);
            return [
                .. Record(rows ? (ushort)0xd2 : (ushort)0xce, Record(rows ? (ushort)0xcd : (ushort)0xcc,
                    Record(0xcb, Dword(-1), new byte[16], [0, 1, role, 0, role, 0, 1], Name(name))), Word(rows ? 2 : 0)),
                .. Record(rows ? (ushort)0xd3 : (ushort)0xcf)
            ];
        }
    }
}
