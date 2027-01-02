using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void ReadParametersSeparatesCompactChoiceLabelsFromValuesAndMultiplicity() {
        using var report = BlankSectionReport([
            .. Record(0x64, Word(11), new byte[3]),
            .. Field("Region", CrystalSavedFieldType.String),
            .. InventoryInput("Region", 0, 11, descriptions: true),
            .. InventoryInput("Territories", 1, 11, multiple: true, lookup: "Items.Region", prompt: "Wybierz język"),
            .. InventoryInput("Customer codes", 2, 6, multiple: true),
            .. InventoryInput("As of", 3, 9),
            .. InventoryInput("Count", 4, 6, command: true)
        ]);
        var inputs = CrystalReport.ReadParameters(report);

        Assert.Equal(5, inputs.Count);
        Assert.True(inputs[0].RestrictsToChoices);
        Assert.False(inputs[0].AllowsMultipleValues);
        Assert.Equal(new[] { ("E", "East"), ("W", "West") },
            inputs[0].Choices.Select(item => (Assert.IsType<string>(item.Value), item.Label)));
        Assert.True(inputs[1].AllowsMultipleValues && inputs[1].RestrictsToChoices);
        Assert.Equal("Wybierz język", inputs[1].Prompt);
        Assert.Equal("Items.Region", inputs[1].LookupField);
        Assert.Null(inputs[0].LookupField);
        Assert.True(inputs[2].AllowsMultipleValues);
        Assert.Empty(inputs[2].Choices);
        Assert.Equal(typeof(double), inputs[2].ValueType);
        Assert.True(inputs[3].IsDateOnly && !inputs[3].AllowsRange);
        Assert.Equal(typeof(DateTime), inputs[3].ValueType);
        Assert.False(inputs[4].AllowsMultipleValues);
        Assert.True(inputs[4].IsCommandParameter);
        Assert.All(inputs.Take(4), parameter => Assert.False(parameter.IsCommandParameter));
        Assert.All(inputs, input => Assert.False(input.IsOptional));
    }

    [Fact]
    public void ReadParametersListsTheChoicesOfAYesOrNoParameter() {
        using var report = BlankSectionReport([.. Record(0x64, Word(14), new byte[3]),
            .. InventoryInput("Pokaż zamówienia", 0, 8, tail: 4)]);

        var input = Assert.Single(CrystalReport.ReadParameters(report));

        Assert.Equal("Pokaż zamówienia", input.Name);
        Assert.Equal(typeof(bool), input.ValueType);
        Assert.Equal([(true, "Tak"), (false, "Nie")], input.Choices.Select(item => (Assert.IsType<bool>(item.Value), item.Label)));
    }

    [Fact]
    public void ReadParametersCanInspectProcedureArgumentsWithoutRunningOrLoadingTheCommand() {
        using var source = BlankSectionReport([.. Record(0x64, Word(14), new byte[3]),
            .. InventoryInput("@Timestamp", 0, 15, command: true),
            .. InventoryInput("@Number", 1, 6, command: true)]);
        var inputs = CrystalReport.ReadParameters(source);

        Assert.Equal(new[] { "@Timestamp", "@Number" }, inputs.Select(input => input.Name));
        Assert.Equal(typeof(DateTime), inputs[0].ValueType);
        Assert.False(inputs[0].IsDateOnly);
        Assert.Equal(typeof(double), inputs[1].ValueType);
        Assert.All(inputs, input => Assert.False(input.IsOptional));
        Assert.All(inputs, input => Assert.True(input.IsCommandParameter));
        source.Position = 0;
        var error = Assert.Throws<NotSupportedException>(() => CrystalReport.Load(source));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.IsType<ReportException>(error.InnerException).Code);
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
        var error = Assert.Throws<ReportException>(() => CrystalReport.ReadParameters(input));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
    }

    [Fact]
    public void ReadParametersPreservesCurrencyAndNumericChoiceTypes() {
        using var source = BlankSectionReport([.. Record(0x64, Word(11), new byte[3]),
            .. InventoryInput("Threshold", 0, 7), .. InventoryInput("Period", 1, 6, descriptions: true)]);
        var inputs = CrystalReport.ReadParameters(source);
        Assert.Equal(typeof(decimal), inputs[0].ValueType);
        Assert.False(inputs[0].IsOptional);
        var choice = Assert.Single(inputs[1].Choices);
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
        var inputs = CrystalReport.ReadParameters(source);

        Assert.Equal(new[] { typeof(DateTime), typeof(decimal), typeof(double) }, inputs.Select(input => input.ValueType));
        Assert.False(inputs[0].IsDateOnly || inputs[0].IsOptional || inputs[1].IsOptional);
        Assert.True(inputs[2].IsOptional && inputs[2].AllowsMultipleValues);
        Assert.Empty(inputs[2].Choices);
    }

    [Theory]
    [InlineData(15, false, 1)]
    [InlineData(7, true, 0)]
    [InlineData(6, false, 0)]
    public void ReadParametersRejectsConflictingTimeAndListOptions(int type, bool multiple, int seconds) {
        using var source = BlankSectionReport([.. Record(0x64, Word(14), new byte[3]),
            .. InventoryInput("Value", 0, (byte)type, multiple, modern: true, seconds: seconds)]);
        Assert.Throws<ReportException>(() => CrystalReport.ReadParameters(source));
    }

    [Fact]
    public void ReadParametersUsesCanonicalScalarNamesForSpacedCaptions() {
        using var source = BlankSectionReport([.. Record(0x64, Word(12), new byte[3]),
            .. InventoryInput("OrderYear", 0, 6, caption: "Order Year", tail: 4),
            .. InventoryInput("MarketCode", 1, 11, caption: "Market Code", tail: 4)]);
        var inputs = CrystalReport.ReadParameters(source);
        Assert.Equal(new[] { "OrderYear", "MarketCode" }, inputs.Select(input => input.Name));
        Assert.Equal(new[] { typeof(double), typeof(string) }, inputs.Select(input => input.ValueType));
        Assert.All(inputs, input => Assert.Empty(input.Choices));
    }

    [Theory]
    [InlineData(12, "Order  Year", "Other", false)]
    [InlineData(12, "Order Year", "ORDER YEAR", false)]
    [InlineData(12, "Order Year", "order year", true)]
    [InlineData(12, "Order Year", "OrderYear", false)]
    [InlineData(12, "Order year", "Other", false)]
    [InlineData(12, "Or derYear", "Other", false)]
    [InlineData(14, "Order Year", "Other", false)]
    public void ReadParametersRejectsAmbiguousOrUnqualifiedCaptions(int version, string caption, string other, bool reverse) {
        var scalar = InventoryInput("OrderYear", reverse ? 1 : 0, 6, caption: caption, tail: 4);
        var second = InventoryInput(other, reverse ? 0 : 1, 6, tail: 4);
        using var source = BlankSectionReport([.. Record(0x64, Word(version), new byte[3]),
            .. (reverse ? second : scalar), .. (reverse ? scalar : second)]);
        Assert.Throws<ReportException>(() => CrystalReport.ReadParameters(source));
    }

    [Theory]
    [InlineData(11, 2)]
    [InlineData(12, 4)]
    public void ReadParametersPreservesNumericSuggestionsWithoutRestrictingInput(int version, int length) {
        using var source = BlankSectionReport([.. Record(0x64, Word(version), new byte[3]),
            .. InventoryInput("Fiscal period", 0, 6, suggestions: true, tail: length)]);
        var input = Assert.Single(CrystalReport.ReadParameters(source));
        Assert.False(input.RestrictsToChoices);
        Assert.False(input.AllowsMultipleValues);
        Assert.False(input.IsOptional);
        var choice = Assert.Single(input.Choices);
        Assert.Equal(12d, Assert.IsType<double>(choice.Value));
        Assert.Equal("Year", choice.Label);
    }

    [Theory]
    [InlineData(11, true, 2)]
    [InlineData(11, false, 4)]
    [InlineData(12, false, 2)]
    [InlineData(14, false, 4)]
    public void ReadParametersRejectsUnqualifiedSuggestionProfiles(int version, bool descriptions, int length) {
        using var source = BlankSectionReport([.. Record(0x64, Word(version), new byte[3]),
            .. InventoryInput("Period", 0, 6, descriptions: descriptions, tail: length, suggestions: true)]);
        Assert.Throws<ReportException>(() => CrystalReport.ReadParameters(source));
    }

    [Theory]
    [InlineData("Product Code")]
    [InlineData("Prodct Code")]
    public void ReadParametersIdentifiesRequiredXiTextRangeByDeclaration(string caption) {
        using var source = BlankSectionReport([.. Record(0x64, Word(11), new byte[3]),
            .. InventoryInput("Product Code", 0, 11, caption: caption, range: true, prompt: "Choose " + caption)]);
        var input = Assert.Single(CrystalReport.ReadParameters(source));
        Assert.Equal("Product Code", input.Name);
        Assert.Equal(typeof(string), input.ValueType);
        Assert.True(input.AllowsRange);
        Assert.False(input.IsOptional);
        Assert.False(input.AllowsMultipleValues);
        Assert.Empty(input.Choices);
    }

    [Theory]
    [InlineData(12, "Prodct Code", "Choose Prodct Code", 2, false)]
    [InlineData(11, "Prodct Code", "Choose Prodct Code", 4, false)]
    [InlineData(11, "Prodct Code", "Choose Product Code", 2, false)]
    [InlineData(11, "Prodxx Code", "Choose Prodxx Code", 2, false)]
    [InlineData(11, "Prodct Code", "Choose Prodct Code", 2, true)]
    public void ReadParametersRejectsInconsistentXiTextRanges(int major, string caption, string prompt, int tail, bool multiple) {
        using var source = BlankSectionReport([.. Record(0x64, Word(major), new byte[3]),
            .. InventoryInput("Product Code", 0, 11, caption: caption, range: true, prompt: prompt, tail: tail, multiple: multiple)]);
        Assert.Throws<ReportException>(() => CrystalReport.ReadParameters(source));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReadParametersRejectsRangeCaptionCollisions(bool reverse) {
        var range = InventoryInput("Product Code", reverse ? 1 : 0, 11, caption: "Prodct Code", range: true, prompt: "Choose Prodct Code");
        var other = InventoryInput("PRODCT CODE", reverse ? 0 : 1, 6);
        using var source = BlankSectionReport([.. Record(0x64, Word(11), new byte[3]),
            .. (reverse ? other : range), .. (reverse ? range : other)]);
        Assert.Throws<ReportException>(() => CrystalReport.ReadParameters(source));
    }

    private static byte[] InventoryInput(string name, int ordinal, byte type, bool multiple = false, bool command = false,
        string lookup = "", bool descriptions = false, int? tail = null, bool modern = false, int seconds = 0,
        string? caption = null, bool suggestions = false, bool range = false, string prompt = "Please select") {
        bool text = type == 11;
        bool numericChoice = type == 6 && (descriptions || suggestions);
        bool timestamp = type == 15 && modern;
        bool textChoices = text && caption is null;
        bool flagChoices = type == 8;
        int choiceCount = textChoices || flagChoices ? 2 : numericChoice ? 1 : 0;
        bool procedure = name.StartsWith("@", StringComparison.Ordinal);
        byte width = type switch { 8 => 2, 9 => 4, _ => 8 };
        byte[] limits = type switch {
            7 when modern => new byte[16],
            6 or 7 => [71, 239, 255, 255, 224, 0, 0, 0, 199, 239, 255, 255, 224, 0, 0, 0],
            11 => [64, 239, 255, 192, .. new byte[12]],
            _ => new byte[16]
        };
        var parameter = Record(0x007a, Record(0x0071, Name(name), text
                ? [11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]
                : [type, 0, width, 0, 0, 0, 1, 0, 0, 0, 0, width]),
            Word(ordinal), FormulaSource(command || modern ? "" : prompt), Word(0), Reference(lookup, 0, lookup == "" ? 0xffff : 0),
            [type], Word(choiceCount), textChoices ? [.. Dword(2), .. Name("E"), .. Dword(2), .. Name("W")] : flagChoices ? [.. Dword(2), .. Word(1), .. Dword(2), .. Word(0)] : numericChoice ? NumberChoice(12) : [],
            Word(0), limits, [0, 0, 0, 1, 0], Enumerable.Repeat(byte.MaxValue, timestamp ? 16 : 32).ToArray(),
            timestamp ? [.. Dword(0x24d9aa), .. Dword(seconds), .. Dword(0x24d9aa), .. Dword(0)] : [],
            [command ? (byte)2 : (byte)0], Word(procedure || (modern && multiple) ? 1 : 0), Word(choiceCount > 0 && !suggestions ? 1 : 0), Word(multiple ? 1 : 0),
            Word(range ? 0 : 1), Word(range ? 1 : 0), new byte[4], Word(modern ? 1 : 0), Name(caption ?? name), [0, 0, 0, 0, descriptions ? (byte)1 : (byte)0,
                multiple && !text && !modern ? (byte)1 : (byte)0, 0, 0],
            textChoices ? [.. Name("East"), .. Name("West")] : flagChoices ? [.. Name("Tak"), .. Name("Nie")] : numericChoice ? Name("Year") : [], [0], Name(lookup),
            Name("crobj://{11111111-2222-2222-2222-222222222222}"), modern ? [0, 0, 0, multiple ? (byte)1 : (byte)0] : new byte[tail ?? (procedure ? 4 : 2)]);
        parameter[3] = 1;
        return parameter;
    }
}
