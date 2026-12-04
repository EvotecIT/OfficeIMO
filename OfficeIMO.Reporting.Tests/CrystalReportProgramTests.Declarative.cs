using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DeclarativeFormulasPreserveForwardBindingsFirstMatchAndTypedValues(bool includeDependencies) {
        var compiled = Compile(DeclarativeDefinition(includeDependencies: includeDependencies), promptLength: 16);
        var parameter = Assert.Single(compiled.Parameters);
        Assert.Equal("LanguageCode", parameter.Name);
        Assert.Equal(new[] { 11d, 9d, 3d }, parameter.Choices.Select(choice => choice.Value));
        Assert.False(parameter.AcceptsValue(5d));
        Assert.True(parameter.AcceptsValue(11d));

        var danish = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000,
            parameters: new Dictionary<string, object> { [parameter.Name] = 11d });
        var german = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000,
            parameters: new Dictionary<string, object> { [parameter.Name] = 9d });
        var defaultLanguage = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000,
            parameters: new Dictionary<string, object> { [parameter.Name] = 3d });
        var caption = Assert.IsType<CrystalDeclarativeFormula>(compiled.ComputedFields[0].Expression);
        Assert.False(caption.RequiresDetailRows);
        Assert.Equal("Mængde", caption.Evaluate(danish, default));
        Assert.Equal("Fallback", caption.Evaluate(german, default));
        Assert.Equal("Fallback", caption.Evaluate(defaultLanguage, default));
        Assert.Equal("EN", compiled.ComputedFields[1].Expression!.Evaluate(defaultLanguage, default));

        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        var special = rows.Rows.Add((short)-1, "Ignored");
        var ordinary = rows.Rows.Add((short)4, "Stock description");
        var unknown = rows.Rows.Add(DBNull.Value, "Missing key");
        var result = Assert.IsType<CrystalDeclarativeFormula>(compiled.ComputedFields[4].Expression);
        Assert.True(result.RequiresDetailRows);
        Assert.Equal("Special", result.Evaluate(danish.Child(null, new[] { special }), default));
        Assert.Equal("Default", result.Evaluate(german.Child(null, new[] { special }), default));
        Assert.Equal("Stock description", result.Evaluate(danish.Child(null, new[] { ordinary }), default));
        Assert.Null(result.Evaluate(danish.Child(null, new[] { unknown }), default));
        Assert.Null(compiled.ComputedFields[5].Expression);
        Assert.Contains("counter", compiled.ComputedFields[5].UnavailableReason);
        Assert.Null(compiled.ComputedFields[6].Expression);
        Assert.Contains("absent", compiled.ComputedFields[6].UnavailableReason);
    }

    [Theory]
    [InlineData(true, "Cyclic")]
    [InlineData(false, "Unresolved declarative calculated field")]
    public void DeclarativeFormulasRejectCyclesAndStaleSerializedOrdinals(bool cycle, string message) {
        var error = Assert.Throws<ReportException>(() => Compile(
            DeclarativeDefinition(languageOrdinal: cycle ? 0 : 3, cycle: cycle), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(message, error.Message);
    }

    [Fact]
    public void DeferredPrintCounterStillRequiresItsOwnNativeVariableDeclaration() {
        var error = Assert.Throws<ReportException>(() =>
            Compile(DeclarativeDefinition(counterName: "DifferentSequence"), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Print-time counter binding", error.Message);
    }

    [Fact]
    public void BackwardAliasChainsCannotBypassTheEvaluationDepthLimit() {
        var error = Assert.Throws<ReportException>(() => Compile(
            DeclarativeDefinition(aliasDepth: 65), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("evaluation depth limit", error.Message);
    }

    [Fact]
    public void RootParameterChoicesShareOneReportItemBudget() {
        var limits = new OfficeLegacyImportLimits { MaxItems = 5 };
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => Compile(
            DeclarativeDefinition(additionalParameter: LanguageParameter("SecondLanguage", 1)), limits, promptLength: 16));
        Assert.Equal(nameof(OfficeLegacyImportLimits.MaxItems), error.LimitName);
    }

    [Fact]
    public void RootCommandParameterRequiresFreshRowsIndependentlyOfRecordSelection() {
        var compiled = Compile(DeclarativeDefinition(additionalParameter: LanguageParameter("Document@", 1, command: true)),
            promptLength: 16);
        Assert.False(compiled.RecordSelectionUsesParameters);
        Assert.True(compiled.CommandUsesParameters);
        var document = Assert.Single(compiled.Parameters, parameter => parameter.Name == "Document@");
        Assert.Equal(typeof(double), document.ValueType);
        Assert.Empty(document.Choices);
    }

    private static byte[] DeclarativeDefinition(bool includeDependencies = true, int languageOrdinal = 1,
        bool cycle = false, string counterName = "Sequence", int aliasDepth = 0, byte[]? additionalParameter = null) {
        string languageReference = cycle ? "@Caption" : "@Language";
        string language = "{" + languageReference + "}";
        string caption = $"Switch({language} = 'dk', 'Lower case', {language} = 'DK', 'Mængde', {language} = 'DK', 'Duplicate', True, 'Fallback')";
        return [
            .. Record(0x016d, Dword(0), Dword(8), Dword(8), Dword(8), new byte[8], Dword(16), Dword(0)),
            .. Record(0x0073, Record(0x0072, Record(0x0071, Name("Code"), [(byte)CrystalSavedFieldType.Int16]))),
            .. Record(0x0073, Record(0x0072, Record(0x0071, Name("Label"), [(byte)CrystalSavedFieldType.String]))),
            .. Calculated("Caption", caption, CrystalSavedFieldType.String, hasFormula: true, hasField: false,
                includeDependencies ? [Reference(languageReference, 1, languageOrdinal)] : []),
            .. Calculated("Language", "Switch({?LanguageCode} = 11, 'DK', {?LanguageCode} = 9, 'DE', True, 'EN')",
                CrystalSavedFieldType.String, hasFormula: false, hasField: false, [Reference("?LanguageCode", 5, 0)]),
            .. Calculated("Price", "{Items.Code}", CrystalSavedFieldType.Number, hasFormula: false, hasField: true, [Reference("Items.Code", 0, 0)]),
            .. Calculated("Description", "{Items.Label}", CrystalSavedFieldType.String, hasFormula: false, hasField: true, [Reference("Items.Label", 0, 1)]),
            .. Calculated("PriceLabel", "If {@Price} <> -1 Then {@Description} Else Switch({@Language} = 'DK', 'Special', True, 'Default')",
                CrystalSavedFieldType.String, hasFormula: true, hasField: true,
                [Reference("@Price", 1, 2), Reference("@Description", 1, 3), Reference("@Language", 1, 1)]),
            .. Calculated("Counter", "WhilePrintingRecords; Global NumberVar Sequence; Sequence := Sequence + 1",
                CrystalSavedFieldType.Number, hasFormula: false, hasField: false, [], printCounter: true),
            .. Calculated("Detached", "{Items.Legacy}", CrystalSavedFieldType.Number, hasFormula: false, hasField: true, []),
            .. LanguageParameter("LanguageCode", 0), .. additionalParameter ?? [],
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2),
            .. Record(0x0116, Word(1)), .. Record(0x0118, Name(counterName), [1, 1]), .. Record(0x0117),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
            .. Enumerable.Range(0, aliasDepth).SelectMany(index => {
                string dependency = index == 0 ? "@Description" : "@Alias" + (index - 1).ToString(CultureInfo.InvariantCulture);
                return Calculated("Alias" + index.ToString(CultureInfo.InvariantCulture), "{" + dependency + "}",
                    CrystalSavedFieldType.String, hasFormula: false, hasField: true, [Reference(dependency, 1, index == 0 ? 3 : 8 + index)]);
            }),
            .. Formula("Saved Data Selection", 23)
        ];
    }

    private static byte[] Calculated(string name, string expression, CrystalSavedFieldType type, bool hasFormula, bool hasField,
        byte[][] references, bool printCounter = false) {
        int width = type == CrystalSavedFieldType.String ? 20 : 8;
        var flags = new byte[19];
        if (hasField) flags[2] = 1;
        if (hasFormula) flags[10] = 1;
        if (printCounter) flags[6] = flags[12] = 1;
        return Record(0x0077, Record(0x0076,
            Record(0x0071, Name(name), [(byte)type], Word(width), Dword(1), [0], Dword(type == CrystalSavedFieldType.String ? 2 * width : width)),
            Word(references.Length), references.SelectMany(reference => reference).ToArray(), FormulaSource(expression), [0], flags),
            new byte[4]);
    }

    private static byte[] LanguageParameter(string name, int ordinal, bool command = false) {
        byte[] choices = command ? [] : [.. NumberChoice(11), .. NumberChoice(9), .. NumberChoice(3)];
        byte[] labels = command ? [] : [.. Name("Danish"), .. Name("German"), .. Name("English")];
        byte[] parameter = Record(0x007a, Record(0x0071, Name(name), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            Word(ordinal), Name(name), Word(0), Reference(string.Empty, 0, 0xffff), [6], Word(command ? 0 : 3),
            choices, Word(0),
            [71, 239, 255, 255, 224, 0, 0, 0, 199, 239, 255, 255, 224, 0, 0, 0],
            [0, 0, 0, 1, 0], Enumerable.Repeat(byte.MaxValue, 32).ToArray(),
            [command ? (byte)2 : (byte)0, 0, 0, 0, command ? (byte)0 : (byte)1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0],
            Name(name), new byte[8], labels,
            [0], Name(string.Empty), Name("crobj://{11111111-2222-3333-4444-555555555555}"), new byte[4]);
        parameter[3] = 1;
        return parameter;
    }

    private static byte[] NumberChoice(double value) {
        long bits = BitConverter.DoubleToInt64Bits(value * 100);
        return [.. Dword(8), .. Dword((int)(bits >> 32)), .. Dword((int)bits)];
    }
}
