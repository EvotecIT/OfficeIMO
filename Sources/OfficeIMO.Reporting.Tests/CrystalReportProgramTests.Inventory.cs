using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void ReadParametersSeparatesCompactChoiceLabelsFromValuesAndMultiplicity() {
        using var report = BlankSectionReport([
            .. Record(0x64, Word(11), new byte[3]),
            .. Field("Region", CrystalSavedFieldType.String),
            .. InventoryInput("Region", 0, 11, descriptions: true),
            .. InventoryInput("Territories", 1, 11, multiple: true, lookup: "Items.Region"),
            .. InventoryInput("Customer codes", 2, 6, multiple: true),
            .. InventoryInput("As of", 3, 9),
            .. InventoryInput("Count", 4, 6, command: true)
        ]);
        var inputs = CrystalReportImport.ReadParameters(report);

        Assert.Equal(5, inputs.Count);
        Assert.True(inputs[0].RestrictsToChoices);
        Assert.False(inputs[0].AllowsMultipleValues);
        Assert.Equal(new[] { ("E", "East"), ("W", "West") },
            inputs[0].GetChoices().Select(item => (Assert.IsType<string>(item.Value), item.Label)));
        Assert.True(inputs[1].AllowsMultipleValues && inputs[1].RestrictsToChoices);
        Assert.True(inputs[2].AllowsMultipleValues);
        Assert.Empty(inputs[2].GetChoices());
        Assert.Equal(typeof(double), inputs[2].ValueType);
        Assert.True(inputs[3].IsDateOnly && !inputs[3].AllowsRange);
        Assert.Equal(typeof(DateTime), inputs[3].ValueType);
        Assert.False(inputs[4].AllowsMultipleValues);
        Assert.All(inputs, input => Assert.False(input.IsOptional));
    }

    [Fact]
    public void ReadParametersCanInspectProcedureArgumentsWithoutRunningOrLoadingTheCommand() {
        using var source = BlankSectionReport([.. Record(0x64, Word(14), new byte[3]),
            .. InventoryInput("@Timestamp", 0, 15, command: true),
            .. InventoryInput("@Number", 1, 6, command: true)]);
        var inputs = CrystalReportImport.ReadParameters(source);

        Assert.Equal(new[] { "@Timestamp", "@Number" }, inputs.Select(input => input.Name));
        Assert.Equal(typeof(DateTime), inputs[0].ValueType);
        Assert.False(inputs[0].IsDateOnly);
        Assert.Equal(typeof(double), inputs[1].ValueType);
        Assert.All(inputs, input => Assert.False(input.IsOptional));
        source.Position = 0;
        var error = Assert.Throws<ReportException>(() => CrystalReportImport.Load(source));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
    }

    [Theory]
    [InlineData(12, "Region", 11, false, 2)]
    [InlineData(11, "Region", 11, false, 1)]
    [InlineData(11, "@Date", 15, true, 4)]
    [InlineData(14, "@Date", 15, false, 4)]
    [InlineData(14, "@Date", 15, true, 2)]
    [InlineData(14, "Date", 15, true, 4)]
    public void ReadParametersRejectsMismatchedCompactAndProcedureDeclarations(int major, string name, int type,
        bool command, int tail) {
        using var input = BlankSectionReport([.. Record(0x64, Word(major), new byte[3]),
            .. InventoryInput(name, 0, (byte)type, command: command, tail: tail)]);
        var error = Assert.Throws<ReportException>(() => CrystalReportImport.ReadParameters(input));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
    }

    [Fact]
    public void ReadParametersPreservesCurrencyAndNumericChoiceTypes() {
        using var source = BlankSectionReport([.. Record(0x64, Word(11), new byte[3]),
            .. InventoryInput("Threshold", 0, 7), .. InventoryInput("Period", 1, 6, descriptions: true)]);
        var inputs = CrystalReportImport.ReadParameters(source);
        Assert.Equal(typeof(decimal), inputs[0].ValueType);
        Assert.False(inputs[0].IsOptional);
        var choice = Assert.Single(inputs[1].GetChoices());
        Assert.Equal(12d, Assert.IsType<double>(choice.Value));
        Assert.Equal("Year", choice.Label);
        Assert.True(inputs[1].RestrictsToChoices);
    }

    [Fact]
    public void ReadParametersDistinguishesTimestampAndCurrencyFromOptionalNumberList() {
        using var source = BlankSectionReport([.. Record(0x64, Word(14), new byte[3]),
            .. InventoryInput("When", 0, 15, modern: true),
            .. InventoryInput("Amount", 1, 7, modern: true),
            .. InventoryInput("Regions", 2, 6, multiple: true, modern: true)]);
        var inputs = CrystalReportImport.ReadParameters(source);

        Assert.Equal(new[] { typeof(DateTime), typeof(decimal), typeof(double) }, inputs.Select(input => input.ValueType));
        Assert.False(inputs[0].IsDateOnly || inputs[0].IsOptional || inputs[1].IsOptional);
        Assert.True(inputs[2].IsOptional && inputs[2].AllowsMultipleValues);
        Assert.Empty(inputs[2].GetChoices());
    }

    [Theory]
    [InlineData(15, false, 1)]
    [InlineData(7, true, 0)]
    [InlineData(6, false, 0)]
    public void ReadParametersRejectsConflictingTimeAndListOptions(int type, bool multiple, int seconds) {
        using var source = BlankSectionReport([.. Record(0x64, Word(14), new byte[3]),
            .. InventoryInput("Value", 0, (byte)type, multiple, modern: true, seconds: seconds)]);
        Assert.Throws<ReportException>(() => CrystalReportImport.ReadParameters(source));
    }

    private static byte[] InventoryInput(string name, int ordinal, byte type, bool multiple = false, bool command = false,
        string lookup = "", bool descriptions = false, int? tail = null, bool modern = false, int seconds = 0) {
        bool text = type == 11;
        bool numericChoice = type == 6 && descriptions;
        bool timestamp = type == 15 && modern;
        int choiceCount = text ? 2 : numericChoice ? 1 : 0;
        bool procedure = name.StartsWith("@", StringComparison.Ordinal);
        byte width = type == 9 ? (byte)4 : (byte)8;
        byte[] limits = type switch {
            7 when modern => new byte[16],
            6 or 7 => [71, 239, 255, 255, 224, 0, 0, 0, 199, 239, 255, 255, 224, 0, 0, 0],
            11 => [64, 239, 255, 192, .. new byte[12]],
            _ => new byte[16]
        };
        var parameter = Record(0x007a, Record(0x0071, Name(name), text
                ? [11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]
                : [type, 0, width, 0, 0, 0, 1, 0, 0, 0, 0, width]),
            Word(ordinal), Name(command || modern ? "" : "Please select"), Word(0), Reference(lookup, 0, lookup == "" ? 0xffff : 0),
            [type], Word(choiceCount), text ? [.. Dword(2), .. Name("E"), .. Dword(2), .. Name("W")] : numericChoice ? NumberChoice(12) : [],
            Word(0), limits, [0, 0, 0, 1, 0], Enumerable.Repeat(byte.MaxValue, timestamp ? 16 : 32).ToArray(),
            timestamp ? [.. Dword(0x24d9aa), .. Dword(seconds), .. Dword(0x24d9aa), .. Dword(0)] : [],
            [command ? (byte)2 : (byte)0], Word(procedure || (modern && multiple) ? 1 : 0), Word(choiceCount > 0 ? 1 : 0), Word(multiple ? 1 : 0),
            Word(1), new byte[6], Word(modern ? 1 : 0), Name(name), [0, 0, 0, 0, descriptions ? (byte)1 : (byte)0,
                multiple && !text && !modern ? (byte)1 : (byte)0, 0, 0],
            text ? [.. Name("East"), .. Name("West")] : numericChoice ? Name("Year") : [], [0], Name(lookup),
            Name("crobj://{11111111-2222-2222-2222-222222222222}"), modern ? [0, 0, 0, multiple ? (byte)1 : (byte)0] : new byte[tail ?? (procedure ? 4 : 2)]);
        parameter[3] = 1;
        return parameter;
    }
}
