using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string GroupField = "Accounts.Region";

    [Theory]
    [InlineData(14, 512, true)]
    [InlineData(14, 514, false)]
    [InlineData(11, 512, false)]
    public void CappedGroupNameWidthPreservesWholeGroupKeys(int version, int width, bool accepted) {
        byte[] label = Record(0x0079, Record(0x0071, [0, 0, 0, 1, 0, 11], Word(255), Dword(1), [0, 0, 0], Word(width)),
            Word(0), [0, 0, 0, 0, 1, 0]);
        var input = Definition(Record(0x0064, Word(version), new byte[3]), groupName: label);
        if (!accepted) {
            Assert.Contains("Group name metadata", Assert.Throws<ReportException>(() => Compile(input)).Message);
            return;
        }
        var program = Compile(input);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        string prefix = new string('a', 254);
        rows.Rows.Add(prefix + "b");
        rows.Rows.Add(prefix + "a");
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        var evaluated = program.Dataset.Execution!.Evaluate(rows, scope, default);
        using var selected = evaluated.Table;
        Assert.Equal(new[] { prefix + "a", prefix + "b" }, evaluated.Groups.Select(group => group.Key));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PrinterSettingsPreserveGroupingAndInterleavedTextFormulaOrdinals(bool formName) {
        var compiled = Compile(Definition(PrinterSettings(formName: formName)));
        Assert.Equal(new[] { 0, 2 }, compiled.ComputedFields.Keys.OrderBy(ordinal => ordinal));
        Assert.Equal("Regional register", Assert.IsType<ReportExpressionDefinition.Literal>(
            compiled.ComputedFields[0].Expression!.Definition).Text);
        Assert.Equal("Account's \"name\"", Assert.IsType<ReportExpressionDefinition.Literal>(
            compiled.ComputedFields[2].Expression!.Definition).Text);

        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Rows.Add("West");
        rows.Rows.Add("East");
        rows.Rows.Add("West");
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        var evaluated = compiled.Dataset.Execution!.Evaluate(rows, scope, default);
        using var selected = evaluated.Table;
        Assert.Equal(new[] { "East", "West" }, evaluated.Groups.Select(group => group.Key));
        Assert.Equal(new[] { 1, 2 }, evaluated.Groups.Select(group => group.Rows.Count));
    }

    [Fact]
    public void GroupDirectionMustBindToItsActualFormulaOrdinal() {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(PrinterSettings(), orderOrdinal: 0)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Conditional group order", error.Message);
    }

    [Theory]
    [InlineData(0x20, false, "Printer settings fields")]
    [InlineData(int.MinValue, false, "Printer settings fields")]
    [InlineData(0, true, "Printer settings boundary")]
    public void UnknownOrMalformedPrinterRecordsDoNotAdvanceToReportExecution(int unknownField, bool malformedBoundary, string message) {
        byte[] printer = PrinterSettings(extraField: unknownField, closingPayload: malformedBoundary ? [0] : null);
        var error = Assert.Throws<ReportException>(() => Compile(Definition(printer)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(message, error.Message);
    }

    [Fact]
    public void ThePrinterFormNameLimitAppliesBeforeConsumingTheReportTextBudget() {
        var limits = new LegacyImportLimits { MaxTextCharacters = 16 };
        var input = Definition(PrinterSettings(formName: true, formLabel: new string('A', 32)));
        var error = Assert.Throws<ReportException>(() => Compile(input, limits));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Printer form name", error.Message);
    }

    [Fact]
    public void TextFormulaRejectsUnqualifiedStatementSequences() {
        var error = Assert.Throws<ReportException>(() => Compile(Definition(PrinterSettings(), text: "\"Literal\"; \"Suffix\"")));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Constant text formula", error.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EmptySelectionRecordsWithTheProducerOptionRetainEveryRow(bool groupSelectionOption) {
        var attributes = new byte[19];
        attributes[16] = 1;
        byte[]? groupSelection = groupSelectionOption
            ? Formula("Group Selection", 2, flags: [0, 0, 1, 0, 1, .. new byte[14]]) : null;
        var compiled = Compile(Definition(PrinterSettings(), selectionAttributes: attributes, groupSelection: groupSelection));
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Rows.Add("West");
        rows.Rows.Add("East");
        rows.Rows.Add("West");
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        using var evaluated = compiled.Dataset.Execution!.Evaluate(rows, scope, default).Table;
        Assert.Equal(new[] { "East", "West", "West" }, evaluated.Rows.Cast<DataRow>().Select(row => (string)row[GroupField]));
        Assert.False(compiled.Dataset.Execution.HasSelection);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EmptySelectionProducerOptionCannotQualifyAnActiveFormula(bool groupSelectionOption) {
        var attributes = new byte[19];
        attributes[2] = 1;
        attributes[groupSelectionOption ? 4 : 10] = 1;
        if (!groupSelectionOption) attributes[16] = 1;
        byte[] active = Formula(groupSelectionOption ? "Group Selection" : "Record Selection", groupSelectionOption ? (byte)2 : (byte)1,
            "{" + GroupField + "} = \"East\"",
            dependency: Reference(GroupField, 0, 0), flags: attributes);
        var error = Assert.Throws<ReportException>(() => Compile(Definition(PrinterSettings(),
            recordSelection: groupSelectionOption ? null : active, groupSelection: groupSelectionOption ? active : null)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Formula attributes", error.Message);
    }

    [Fact]
    public void EmptyGroupSelectionRejectsAnOverlongSourceMarker() {
        byte[] groupSelection = Formula("Group Selection", 2, flags: [0, 0, 0x80, 1, 0, 1, .. new byte[14]]);
        var error = Assert.Throws<ReportException>(() => Compile(Definition(PrinterSettings(), groupSelection: groupSelection)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Formula attributes", error.Message);
    }

    private static CrystalCompiledDefinition Compile(byte[] definition, LegacyImportLimits? limits = null, long promptLength = 0) {
        limits ??= new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(definition, limits, default);
        return CrystalReportProgram.Read(definition, fields, promptLength, limits, default);
    }

    private static byte[] Definition(byte[] printer, int orderOrdinal = 1, string text = "'Account''s \"name\"'",
        byte[]? selectionAttributes = null, byte[]? recordSelection = null, int topGroupCount = 0, byte[]? groupLayout = null,
        byte[]? groupSelection = null, byte[]? groupOrder = null, byte[]? groupName = null, byte[]? reportOptions = null,
        CrystalSavedFieldType regionType = CrystalSavedFieldType.String, byte[]? promptDirectory = null) => [
        .. printer,
        .. Record(0x016d, promptDirectory ?? new byte[32]),
        .. Field("Region", regionType),
        .. TextFormula("Title", "\"Regional register\"", "Regional register".Length),
        .. groupOrder ?? Formula("Group #1 Order", 5, "if IsNull ({" + GroupField + "})\r\nthen 2\r\nelse 2",
            [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], Reference(GroupField, 0, 0), [0, 0, 1, .. new byte[16]]),
        .. TextFormula("Caption", text, "Account's \"name\"".Length),
        .. recordSelection ?? Formula("Record Selection", 1, flags: selectionAttributes),
        .. groupSelection ?? Formula("Group Selection", 2, flags: selectionAttributes),
        .. groupLayout ?? [.. Group(orderOrdinal, topGroupCount), .. Record(0x00e6)],
        .. groupName ?? Record(0x0079, Record(0x0071, [0, 0, 0, 1, 0, 11], Word(12), Dword(1), [0, 0, 0], Word(24)),
            Word(0), [0, 0, 0, 0, 1, 0]),
        .. reportOptions ?? Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
            [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
        .. Formula("Saved Data Selection", 23, flags: selectionAttributes)
    ];

    private static byte[] PrinterSettings(bool formName = false, int extraField = 0, byte[]? closingPayload = null, string formLabel = "Letter") {
        byte[] device = formName
            ? [.. Dword(0x10003 | extraField), .. Word(2), .. Word(1), .. Name(formLabel)]
            : [.. Dword(0x0403 | extraField), .. Word(1), .. Word(9), .. Word(300)];
        return [.. Record(0x0005, Word(1)), .. Record(0x0007, device), .. Record(0x0006, closingPayload ?? [])];
    }

    private static byte[] Group(int orderOrdinal, int topGroupCount = 0, string field = GroupField, int fieldOrdinal = 0,
        byte interval = 0, byte fieldPool = 0, (string Name, int Ordinal)? groupLabel = null, string orderName = "@Group #1 Order",
        bool compact = false, int topMode = 1, (string Field, int Index)? parent = null) {
        byte[] unset = Reference(string.Empty, 0, 0xffff);
        return Record(0x00e5, Reference(field, fieldPool, fieldOrdinal), [interval, 0, 0], Name("Other"), Word(topGroupCount), Word(topMode), Name("Other"),
            Reference(groupLabel?.Name ?? "Group #1 Name", 4, groupLabel?.Ordinal ?? 0), Reference(orderName, 1, orderOrdinal),
            Word(0xffff), new byte[10], unset, Word(parent.HasValue ? 1 : 0),
            parent is { } id ? Reference(id.Field, 0, id.Index) : unset,
            parent.HasValue ? Reference(field, fieldPool, fieldOrdinal) : unset, new byte[13], unset, Word(0), unset, Word(0),
            compact ? [] : [.. Word(topGroupCount), .. new byte[9]]);
    }

    private static byte[] TextFormula(string name, string expression, int length) =>
        Formula(name, 0, expression, [11, .. Word(length + 1), .. Dword(1), 0, .. Dword(2 * (length + 1))]);

    private static byte[] Formula(string name, byte kind, string expression = "", byte[]? type = null,
        byte[]? dependency = null, byte[]? flags = null) =>
        Record(0x0077, Record(0x0076,
            Record(0x0071, Name(name), type ?? [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(dependency is null ? 0 : 1), dependency ?? [], FormulaSource(expression), [kind], flags ?? new byte[19]), new byte[4]);

    private static byte[] FormulaSource(string expression) {
        byte[] source = Encoding.UTF8.GetBytes(expression);
        return [.. Dword(source.Length + 1), .. source, 0];
    }

    private static byte[] Record(ushort tag, params byte[][] payload) {
        byte[] content = payload.SelectMany(part => part).ToArray();
        return [(byte)(0xa0 | tag >> 8), (byte)tag, 7, 0, .. Word(content.Length), .. content];
    }

    private static byte[] Reference(string name, byte pool, int ordinal) => [.. Name(name), pool, .. Word(ordinal)];
    private static byte[] Name(string value) => [.. Dword(Encoding.UTF8.GetByteCount(value) + 1), .. Encoding.UTF8.GetBytes(value), 0];
    private static byte[] Word(int value) => [(byte)(value >> 8), (byte)value];
    private static byte[] Dword(int value) => [.. Word(value >> 16), .. Word(value)];
}
