using System.Data;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void ParameterInventoryReadsTypedInputsEvenWhenSelectionCannotRun() {
        using var source = OptionalParameterReport("Unknown({?Transport})");
        Assert.Throws<NotSupportedException>(() => CrystalReport.Load(source));
        source.Position = 0;
        var parameters = CrystalReport.ReadParameters(source);
        Assert.True(source.CanRead);
        Assert.Equal(new[] { "LanguageCode", "Transport", "Market", "Booked" }, parameters.Select(parameter => parameter.Name));
        Assert.False(parameters[0].IsOptional);
        Assert.Equal(typeof(double), parameters[0].ValueType);
        Assert.True(parameters[0].RestrictsToChoices);
        var languages = parameters[0].Choices;
        Assert.Equal(new[] { (11d, "Danish"), (9d, "German"), (3d, "English") },
            languages.Select(item => (Assert.IsType<double>(item.Value), item.Label)));
        if (languages is IList<ReportParameterChoice> list) {
            Assert.Throws<NotSupportedException>(() => list.RemoveAt(0));
        }
        Assert.False(parameters[1].RestrictsToChoices);
        Assert.Equal(65534, parameters[1].MaxLength);
        Assert.Equal(new[] { "Air", "Sea" }, parameters[1].Choices.Select(item => Assert.IsType<string>(item.Value)));
        Assert.All(parameters.Skip(1).Take(2), choice => {
            Assert.True(choice.IsOptional);
            Assert.True(choice.AllowsMultipleValues);
            Assert.Equal(typeof(string), choice.ValueType);
        });
        Assert.True(parameters[3].IsOptional && parameters[3].IsDateOnly && parameters[3].AllowsRange);
        Assert.Equal(typeof(DateTime), parameters[3].ValueType);
    }

    [Fact]
    public void ParameterInventoryReturnsInclusiveCommandLimitsWithoutSelectingAValue() {
        using var source = BlankSectionReport(DeclarativeDefinition(
            additionalParameter: LanguageParameter("Quantity", 1, command: true, bounds: (-3.5, 42))));
        var quantity = Assert.Single(CrystalReport.ReadParameters(source), item => item.Name == "Quantity");
        Assert.Equal(-3.5d, quantity.Minimum);
        Assert.Equal(42d, quantity.Maximum);
        Assert.Null(quantity.MaxLength);
        Assert.False(quantity.RestrictsToChoices);
        Assert.Empty(quantity.Choices);
    }

    [Fact]
    public void ParameterInventoryRejectsConflictsAndChargesEachDeclarationAndChoice() {
        using var duplicate = BlankSectionReport(DeclarativeDefinition(additionalParameter: LanguageParameter("languagecode", 1)));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() => CrystalReport.ReadParameters(duplicate)).Code);
        using var source = BlankSectionReport(DeclarativeDefinition());
        var options = new CrystalReportLoadOptions { Limits = new LegacyImportLimits { MaxItems = 3 } };
        Assert.Throws<OfficeLimitExceededException>(() => CrystalReport.ReadParameters(source, options));
        source.Position = 0;
        options.Limits.MaxItems = 4;
        Assert.Equal("LanguageCode", Assert.Single(CrystalReport.ReadParameters(source, options)).Name);
    }

    [Fact]
    public void UntrustedDefaultsLowerTheFileSizeTheReadersCheck() {
        long untrusted = CrystalReportLoadOptions.UntrustedDefaults.EffectiveLimits().MaxInputBytes;
        Assert.True(untrusted < new CrystalReportLoadOptions().EffectiveLimits().MaxInputBytes);
    }

    [Fact]
    public void CrystalOptionalMembershipFiltersPreserveTypedValuesAndPreparedSelections() {
        using var source = OptionalParameterReport();
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 200);
        var plan = definition.Compile(ReportOutputs.Json);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Region", typeof(string));
        rows.Columns.Add("Items.Booked", typeof(DateTime));
        var firstDay = new DateTime(2026, 4, 1);
        var secondDay = firstDay.AddDays(1);
        rows.Rows.Add((short)1, "Air", "Europe", firstDay);
        rows.Rows.Add((short)2, "Sea", "America", firstDay);
        rows.Rows.Add((short)3, "Road", "Europe", secondDay);
        rows.Rows.Add((short)4, "Sea", "Europe", secondDay);
        rows.Rows.Add((short)5, DBNull.Value, "Europe", DBNull.Value);
        rows.Rows.Add((short)6, "air", "Europe", firstDay);
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        Assert.Equal(new short[] { 1, 2, 3, 4, 5, 6 }, Ids(plan.Prepare(options)));

        string[] transport = ["Air", "Road"];
        options.Parameters.Set("Transport", transport);
        options.Parameters.Set("Market", "Europe");
        var prepared = plan.Prepare(options);
        transport[0] = "Sea";
        options.Parameters.Set("Booked", firstDay);
        Assert.Equal(new short[] { 1, 3 }, Ids(prepared));
        Assert.Empty(Ids(plan.Prepare(options)));
        options.Parameters.Set("Booked", secondDay);
        Assert.Equal(new short[] { 3, 4 }, Ids(plan.Prepare(options)));

        options.Parameters.Set("Transport", Array.Empty<string>());
        options.Parameters.Set("Booked", null);
        Assert.Equal(new short[] { 1, 3, 4, 5, 6 }, Ids(plan.Prepare(options)));
        options.Parameters.SetRange("Booked", firstDay, secondDay, includeLowerBound: false);
        Assert.Equal(new short[] { 3, 4 }, Ids(plan.Prepare(options)));
        options.Parameters.SetRange("Booked", null, secondDay, includeUpperBound: false);
        Assert.Equal(new short[] { 1, 6 }, Ids(plan.Prepare(options)));
        options.Parameters.SetRange("Booked", secondDay, firstDay);
        var reversed = Assert.Throws<ReportException>(() => plan.Prepare(options));
        Assert.Equal("REPORT_PARAMETER_RANGE", reversed.Code);
        Assert.Equal("Booked", reversed.Location);
        options.Parameters.Set("Booked", firstDay.AddHours(1));
        var timestamp = Assert.Throws<ReportException>(() => plan.Prepare(options));
        Assert.Equal("REPORT_PARAMETER_TYPE", timestamp.Code);
        Assert.Equal("Booked", timestamp.Location);
        options.Parameters.Set("Booked", null);
        options.Parameters.Set("Transport", new[] { 1 });
        var invalid = Assert.Throws<ReportException>(() => plan.Prepare(options));
        Assert.Equal("REPORT_PARAMETER_TYPE", invalid.Code);
        Assert.Equal("Transport", invalid.Location);

        static short[] Ids(PreparedReport prepared) =>
            prepared.Run().Tables.Single().Rows.Cast<DataRow>().Select(row => (short)row["Items.Code"]).ToArray();
    }

    [Fact]
    public void CrystalOptionalMembershipRejectsAFormulaWithAContradictoryDependency() {
        using var source = OptionalParameterReport(
            "(Not HasValue({?Transport}) or {Items.Region} in {?Transport}) "
            + "and (Not HasValue({?Market}) or {Items.Region} in {?Market}) "
            + "and (Not HasValue({?Booked}) or {Items.Booked} in {?Booked})");
        var invalid = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(source, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", invalid.Code);
        Assert.StartsWith("Record Selection at character", invalid.Location);
    }

    private static MemoryStream OptionalParameterReport(string? selectionSource = null) {
        selectionSource ??= "(Not HasValue({?Transport}) or {Items.Label} in {?Transport}) "
            + "and (Not HasValue({?Market}) or {Items.Region} in {?Market}) "
            + "and (Not HasValue({?Booked}) or {Items.Booked} in {?Booked})";
        byte[] selection = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(6), Reference("?Transport", 5, 1), Reference("Items.Label", 0, 1),
            Reference("?Market", 5, 2), Reference("Items.Region", 0, 2),
            Reference("?Booked", 5, 3), Reference("Items.Booked", 0, 3),
            FormulaSource(selectionSource), [1], [0, 0, 1, .. new byte[7], 1, .. new byte[8]]), new byte[4]);
        byte[] parameters = [
            .. OptionalParameter("Transport", 1, ["Air", "Sea"]),
            .. OptionalParameter("Market", 2, ["America", "Europe"]),
            .. OptionalParameter("Booked", 3, null)
        ];
        return BlankSectionReport([.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(additionalParameter: parameters, recordSelection: selection,
                extraFields: [.. Field("Region", CrystalSavedFieldType.String), .. Field("Booked", CrystalSavedFieldType.Date)])]);
    }

    private static byte[] OptionalParameter(string name, int ordinal, string[]? values) {
        bool text = values is not null;
        byte type = text ? (byte)11 : (byte)9;
        string[] choices = values ?? [];
        byte[] neutralDates = text ? [] : [.. Dword(0x24d9aa), .. Dword(0x24d9aa)];
        byte[] parameter = Record(0x007a,
            Record(0x0071, Name(name), text
                ? [type, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]
                : [type, 0, 4, 0, 0, 0, 1, 0, 0, 0, 0, 4]),
            Word(ordinal), Name(string.Empty), Word(0), Reference(string.Empty, 0, 0xffff), [type], Word(choices.Length),
            choices.SelectMany(value => Dword(value.Length + 1).Concat(Name(value))).ToArray(),
            Word(0), new byte[16], [0, 0, 0, 1, 0], neutralDates,
            Enumerable.Repeat(byte.MaxValue, 32 - neutralDates.Length).ToArray(),
            text ? [0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1]
                : [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1], Name(name), new byte[8],
            choices.SelectMany(_ => Name(string.Empty)).ToArray(), [0], Name(string.Empty),
            Name("crobj://{11111111-2222-2222-2222-222222222222}"), [0, 0, 0, 1]);
        parameter[3] = 1;
        return parameter;
    }
}
