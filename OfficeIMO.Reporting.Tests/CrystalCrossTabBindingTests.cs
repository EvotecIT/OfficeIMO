using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class CrystalCrossTabBindingTests {
    private const int ObjectKey = 0x42;
    private const string RowField = "Orders.Region";
    private const string ColumnField = "Orders.Product";
    private const string AmountField = "Orders.Amount";
    private const string SelectionField = "Orders.Country";
    private const string RowOrder = "Row #16897 Order";
    private const string ColumnOrder = "Column #16897 Order";

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void ChartAndCrossTabBindingsPreserveReportSelectionAndSummaryScope(int chartSource) {
        var compiled = Compile(Definition(chartSource: chartSource));

        var matrix = Assert.Single(compiled.CrossTabs);
        Assert.Equal(ObjectKey, matrix.ObjectKey);
        Assert.Equal(RowField, matrix.RowField.Name);
        Assert.Equal(ColumnField, matrix.ColumnField.Name);
        Assert.Equal(AmountField, matrix.ValueField.Name);
        Assert.Equal(typeof(decimal), matrix.ValueField.ClrType);
        Assert.Equal(0, matrix.SummaryOrdinal);
        Assert.Equal(1, Assert.Single(compiled.Summaries).Index);

        using var rows = new DataTable();
        rows.Columns.Add(RowField, typeof(string));
        rows.Columns.Add(ColumnField, typeof(string));
        rows.Columns.Add(AmountField, typeof(decimal));
        rows.Columns.Add(SelectionField, typeof(string));
        rows.Rows.Add("West", "Seats", 31.25m, "Canada");
        rows.Rows.Add("East", "Helmets", 99m, "USA");
        rows.Rows.Add("East", "Seats", 2m, "Canada");
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        var evaluated = compiled.Dataset.Execution!.Evaluate(rows, scope, default);
        using var selected = evaluated.Table;
        Assert.Equal(new[] { "West", "East" }, selected.Rows.Cast<DataRow>().Select(row => Assert.IsType<string>(row[RowField])));
        Assert.Empty(evaluated.Groups);
        Assert.Equal(33.25m, Assert.IsType<decimal>(Assert.Single(evaluated.Summaries).Value));
    }

    [Fact]
    public void CrossTabRejectsAFormulaReferenceToTheOtherAxis() {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(rowOrderOrdinal: 1)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("axis binding", error.Message);
    }

    [Fact]
    public void NativeXiCompactCrossTabBindsItsDateColumnAsACalendarYear() {
        var binding = Assert.Single(Compile(Definition(compactAxis: true, interval: 7)).CrossTabs);
        Assert.Equal(typeof(DateTime), binding.ColumnField.ClrType);
        Assert.Equal(ReportCrossTabGrouping.CalendarYear, binding.ColumnGrouping);
    }

    [Theory]
    [InlineData(5, 11, "Cross-tab axis order")]
    [InlineData(7, 12, "Compact cross-tab axis options")]
    [InlineData(0, 11, "Cross-tab axis field type")]
    public void NativeCompactCrossTabDoesNotInferDateIntervals(byte interval, int version, string diagnostic) {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(compactAxis: true, interval: interval, version: version)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(diagnostic, error.Message);
    }

    [Fact]
    public void CrossTabRejectsAnUnmatchedMeasure() {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(measureKey: ObjectKey + 1)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("cross-tab summary", error.Message);
    }

    [Fact]
    public void CrossTabRejectsReportSelectionInsideItsObjectScope() {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(childRecord: Selection())));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Cross-tab definition record 0077", error.Message);
    }

    [Fact]
    public void CrossTabRejectsAConflictingPrintableSourceFieldWithoutASavedCatalog() {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(conflictingField: true)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("consistent qualified reference", error.Message);
    }

    [Fact]
    public void CrossTabRejectsAnAxisWithNoClosingRecord() {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(missingAxisEnd: true)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("axis boundary", error.Message);
    }

    [Fact]
    public void CrossTabRejectsAChartBoundToADifferentObject() {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(chartKey: ObjectKey + 1)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Unmatched cross-tab bindings", error.Message);
    }

    [Fact]
    public void UnknownChartSourceRetainsTheDataDiagnosticAfterPushedFieldDiscovery() {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(chartSource: 9)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("chart source", error.Message);
    }

    [Fact]
    public void ChartRejectsReportSelectionInsideItsObjectScope() {
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(Definition(), limits, default);
        var error = Assert.Throws<ReportException>(() =>
            CrystalReportProgram.Read(Definition(chartSource: 0, chartBodyExtra: Selection()), fields, 0, limits, default));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Expected Crystal record 011d", error.Message);
    }

    private static CrystalCompiledDefinition Compile(byte[] definition) {
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(definition, limits, default);
        return CrystalReportProgram.Read(definition, fields, 0, limits, default);
    }

    private static byte[] Definition(int rowOrderOrdinal = 0, int measureKey = ObjectKey, byte[]? childRecord = null,
        bool conflictingField = false, bool missingAxisEnd = false, int chartKey = ObjectKey,
        int chartSource = 2, byte[]? chartBodyExtra = null, bool compactAxis = false, byte interval = 0, int version = 11) {
        byte[] header = Record(0x00b8, Record(0x009e),
            [0, 1, 0, 1], new byte[16], Word(ObjectKey << 8), new byte[31]);
        byte[] references = [.. new byte[4], .. Enumerable.Repeat(byte.MaxValue, 8), .. new byte[15], 1, 0, 0, 0];
        byte[] axisEnd = Record(0x00e6);
        return [
            .. (compactAxis ? Record(0x0064, Word(version), new byte[3]) : []),
            .. Record(0x016d, new byte[32]),
            .. Declaration("Region", CrystalSavedFieldType.String),
            .. Declaration("Product", compactAxis ? CrystalSavedFieldType.DateTime : CrystalSavedFieldType.String),
            .. Declaration("Amount", CrystalSavedFieldType.Currency), .. Declaration("Country", CrystalSavedFieldType.String),
            .. Formula(RowOrder, 5, "if IsNull ({" + RowField + "})\r\nthen 2\r\nelse 2", Reference(RowField, 0, 0)),
            .. Formula(ColumnOrder, 5, "if IsNull ({" + ColumnField + "})\r\nthen 2\r\nelse 2", Reference(ColumnField, 0, 1)),
            .. Summary(0, measureKey), .. Summary(1, 0),
            .. AxisName(1), .. AxisName(2), .. Selection(),
            .. Formula("Group Selection", 2, string.Empty),
            .. Record(0x008d), .. Record(0x00b9, header, references),
            .. Axis(string.Empty, compact: compactAxis), .. axisEnd,
            .. Axis(ColumnField, fieldOrdinal: 1, orderName: ColumnOrder, orderOrdinal: 1, compact: compactAxis, interval: interval), .. axisEnd,
            .. Axis(string.Empty, compact: compactAxis), .. axisEnd,
            .. Axis(RowField, orderName: RowOrder, orderOrdinal: rowOrderOrdinal, compact: compactAxis), .. missingAxisEnd ? [] : axisEnd,
            .. childRecord ?? [], .. Record(0x00ba), .. Chart(chartSource, chartKey, chartBodyExtra),
            .. conflictingField ? Record(0x009f, Record(0x009e), Reference("Conflicting.Region", 0, 0), new byte[9]) : [],
            .. Record(0x008e),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
            .. Formula("Saved Data Selection", 23, string.Empty)
        ];
    }

    private static byte[] Declaration(string name, CrystalSavedFieldType type) =>
        Record(0x0073, Record(0x0072, Record(0x0071, Name(name), [(byte)type])));

    private static byte[] Chart(int source, int key, byte[]? bodyExtra) => [
        .. Record(0x00b4, Record(0x00b3, Record(0x00ae)), new byte[4]),
        .. Record(0x00be), .. Record(0x00fd), .. Record(0x00ed), .. Record(0x0009),
        .. Record(0x0128), .. Record(0x011c, [0, 0, (byte)source, 0, source == 1 ? (byte)2 : (byte)1]),
        .. ChartSource(source, key), .. bodyExtra ?? [],
        .. Record(0x011d), .. Record(0x0121), .. Record(0x0129), .. Record(0x00b5)
    ];

    private static byte[] ChartSource(int source, int key) => source switch {
        0 => [.. Record(0x0126, new byte[4]), .. Summary(1, 0), .. Axis(RowField), .. Record(0x00e6),
            .. Record(0x013f, Word(0)), .. Record(0x0140), .. Record(0x013f, Word(1)), .. Record(0x0140), .. Record(0x0127)],
        1 => [.. Record(0x011f, new byte[4]), .. Record(0x0120)],
        _ => [.. Record(0x0122, Word((key << 8) | 1), [0, 0, 0, 0, 0, 1]), .. Record(0x0123)]
    };

    private static byte[] Axis(string field, int fieldOrdinal = 0, string? orderName = null, int orderOrdinal = 0,
        bool compact = false, byte interval = 0) {
        byte[] unset = Reference(string.Empty, 0, 0xffff);
        byte[] fieldReference = orderName is null ? unset : Reference(field, 0, fieldOrdinal);
        string label = fieldOrdinal == 0 ? "Row #1 Name" : "Column #1 Name";
        byte[] labelReference = orderName is null ? unset : Reference(label, 4, fieldOrdinal);
        byte[] orderReference = orderName is null ? unset : Reference("@" + orderName, 1, orderOrdinal);
        return Record(0x00e5, fieldReference, [interval, 0, 0], Name("Other"), Word(0), Word(1), Name("Other"),
            labelReference, orderReference, Word(0xffff), new byte[10], unset, Word(0), unset, unset,
            new byte[13], unset, Word(0), unset, compact ? Word(0xf530) : new byte[13]);
    }

    private static byte[] AxisName(int axis) =>
        Record(0x0079, Record(0x0071, [0, 0, 0, 1, 0, 11], Word(12), [0, 0, 0, 1, 0, 0, 0], Word(24)),
            Word((axis << 8) | ObjectKey), [0, 0, 0, 0, 1, 0]);

    private static byte[] Summary(int kind, int key) =>
        Record(0x007f, Record(0x007e, Record(0x0071, [0, 0, 0, 1, 0, 7, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            new byte[4], Reference(AmountField, 0, 2), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(kind), Word(key));

    private static byte[] Selection() =>
        Formula("Record Selection", 1, "{" + SelectionField + "} = \"Canada\"", Reference(SelectionField, 0, 3));

    private static byte[] Formula(string name, byte kind, string expression, params byte[][] references) {
        byte[] type = kind == 5 ? [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8] : [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2];
        byte present = expression.Length == 0 ? (byte)0 : (byte)1;
        byte[] body = Record(0x0076, Record(0x0071, Name(name), type), Word(references.Length),
            references.SelectMany(reference => reference).ToArray(), Name(expression),
            [kind, 0, 0, present, 0, 0, 0, 0, 0, 0, 0, kind == 1 ? present : (byte)0], new byte[8]);
        return Record(0x0077, body, new byte[4]);
    }

    private static byte[] Record(ushort tag, params byte[][] payload) {
        byte[] content = payload.SelectMany(part => part).ToArray();
        return [(byte)(0xa0 | tag >> 8), (byte)tag, 0x07, 0x00, .. Word(content.Length), .. content];
    }

    private static byte[] Reference(string name, byte pool, int ordinal) => [.. Name(name), pool, .. Word(ordinal)];

    private static byte[] Name(string value) =>
        [0, 0, .. Word(value.Length + 1), .. Encoding.ASCII.GetBytes(value), 0];

    private static byte[] Word(int value) => [(byte)(value >> 8), (byte)value];
}
