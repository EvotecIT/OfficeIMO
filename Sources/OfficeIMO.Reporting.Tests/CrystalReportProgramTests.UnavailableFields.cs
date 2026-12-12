using System.Data;
using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CrystalUnavailableFormulaGraphLetsIndependentFieldsRunAndDiagnosesPrintUse(bool directMissingFields) {
        byte[] layout = RecordScopedPageLayout();
        byte[] source = [.. UnavailableFormulaDefinition(directMissingFields: directMissingFields), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add((short)7, "Available");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        options.Parameters.Set("LanguageCode", 11d);

        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        Assert.Equal(new[] { "Available header", "Available", "Available" },
            page.Items.OfType<PlacedReportText>().Select(item => item.Value));

        byte[] missingFooter = RecordScopedPageLayout(footerName: "@Legacy alias", footerIndex: 12);
        CheckMissingPrint(() => CrystalLayoutReader.Read(missingFooter, fields, program, null!, 200, limits, default));
        var conditionProgram = CrystalReportProgram.Read(UnavailableFormulaDefinition(legacyCondition: true,
                directMissingFields: directMissingFields),
            fields, 16, limits, default);
        CheckMissingPrint(() => CrystalLayoutReader.Read(layout, fields, conditionProgram, null!, 200, limits, default));

        var wrongSlot = Assert.Throws<ReportException>(() => Compile(UnavailableFormulaDefinition(aliasOrdinal: 7,
            directMissingFields: directMissingFields), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", wrongSlot.Code);
        Assert.Equal("Legacy alias", wrongSlot.Location);
        Assert.Contains("Unresolved declarative calculated field", wrongSlot.Message);

        static void CheckMissingPrint(Action read) {
            var failure = Assert.Throws<ReportException>(read);
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
            Assert.Contains("CompanyInfo.AddressFull", failure.Message);
        }
    }

    [Fact]
    public void CrystalUnavailableImplicitSumStaysDormantWhileStandaloneSumRequiresItsField() {
        byte[] source = UnavailableFormulaDefinition();
        var program = Compile(source, promptLength: 16);
        Assert.Null(program.ComputedFields[13].Expression);
        Assert.Contains("Items.Legacy", program.ComputedFields[13].UnavailableReason);

        byte[] standalone = Record(0x007f,
            Record(0x007e, Record(0x0071, [0, 0, 0, 1, 0, 6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
                new byte[4], Reference("@Detached", 1, 6), Reference(string.Empty, 0, 0xffff), new byte[4]),
            Word(1), Word(0));
        var failure = Assert.Throws<ReportException>(() => Compile([.. source, .. standalone], promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Equal("Detached", failure.Location);
        Assert.Contains("Items.Legacy", failure.Message);
    }

    [Theory]
    [InlineData(null, false, "Present")]
    [InlineData(null, true, null)]
    [InlineData("Number", true, "Interest 12.50%")]
    [InlineData("String", false, null)]
    public void DormantNativeToTextRequiresItsMissingInputOnlyWhenPlaced(string? bindingType, bool placeFormula, string? expected) {
        byte[] caption = Calculated("Interest", "Switch({@Language} = 'DK', 'Interest ' + ToText({Items.Rate}) + '%', True, ToText({Items.Rate}))",
            CrystalSavedFieldType.String, hasFormula: true, hasField: true, []);
        CrystalSavedFieldType? type = bindingType is null ? null : (CrystalSavedFieldType)Enum.Parse(typeof(CrystalSavedFieldType), bindingType);
        byte[] content = [.. DeclarativeDefinition(extraFormulas: caption, extraFields: type is { } fieldType ? Field("Rate", fieldType) : []),
            .. (type.HasValue ? Sort("Items.Rate", 2) : []),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false,
                displayedDetail: placeFormula ? ("@Interest", 7, false, null) : null)];
        using var source = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(content)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
        if (type == CrystalSavedFieldType.String) {
            var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(source, [], useSavedData: false, 360));
            Assert.StartsWith("Interest", failure.Location);
            Assert.Contains("requires a Number or Date operand", failure.Message);
            return;
        }

        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        if (type.HasValue) {
            rows.Columns.Add("Items.Rate", typeof(double));
            rows.Rows.Add((short)7, "Present", 12.5d);
        } else {
            rows.Rows.Add((short)7, "Present");
        }
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11);
        var data = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal("Present", Assert.Single(data.Tables).Rows[0]["Items.Label"]);
        if (expected is null) {
            var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
            Assert.Contains("Items.Rate", failure.Message);
            return;
        }
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(expected, Assert.Single(Assert.Single(output.Pages).Items.OfType<PlacedReportText>()).Value);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void DormantNativeNumericChoicePreservesTheMissingFieldDiagnostic(bool placeFormula, bool declaresDependency) {
        byte[] total = Calculated("Gross", "If {Items.ForeignGross} <> 0 Then {Items.ForeignGross} Else {Items.Code}",
            CrystalSavedFieldType.Number, hasFormula: false, hasField: true,
            declaresDependency ? [Reference("Items.Code", 0, 0)] : []);
        byte[] content = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: total),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false,
                displayedDetail: placeFormula ? ("@Gross", 7, true, null) : null)];
        using var source = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(content)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
        if (declaresDependency) {
            var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(source, [], useSavedData: false, 360));
            Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
            Assert.Contains("Undeclared declarative formula dependency", failure.Message);
            return;
        }

        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(42.25d, "Present");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11);
        var data = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(42.25d, Assert.Single(data.Tables).Rows[0]["Items.Code"]);
        if (placeFormula) {
            var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
            Assert.Contains("Items.ForeignGross", failure.Message);
            return;
        }
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal("Present", Assert.Single(Assert.Single(output.Pages).Items.OfType<PlacedReportText>()).Value);
    }

    private static byte[] UnavailableFormulaDefinition(bool legacyCondition = false, int aliasOrdinal = 11, bool directMissingFields = false) {
        byte[] flags = new byte[19];
        flags[2] = flags[4] = 1;
        byte[] formulas = [
            .. Calculated("Legacy street", "{CompanyInfo.AddressFull}", CrystalSavedFieldType.String, false, true, []),
            .. (legacyCondition
                ? PrintCondition("Section_Visibility", 22, "{@Legacy alias} = 'hide'", [Reference("@Legacy alias", 1, 12)], 1)
                : PrintCondition("Section_Visibility", 22, "{Items.Label} = 'hide'", [Reference("Items.Label", 0, 1)], 1)),
            .. Calculated("Page", "{@Description} + ' header'", CrystalSavedFieldType.String, false, true,
                [Reference("@Description", 1, 3)]),
            .. Calculated("Last label", "{Items.Label}", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Label", 0, 1)]),
            .. Calculated("Legacy label", directMissingFields
                ? "{@Description} + ': ' + {CompanyInfo.AddressFull} + ' / ' + {CompanyInfo.AddressPostal}"
                : "{@Legacy street} + ' ' + {@Description}", CrystalSavedFieldType.String, false, true, []),
            .. Calculated("Legacy alias", "{@Legacy label}", CrystalSavedFieldType.String, false, true,
                [Reference("@Legacy label", 1, aliasOrdinal)]),
            .. Formula("Legacy sum", 0, "Sum({@Detached})", [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], flags: flags)
        ];
        return DeclarativeDefinition(extraFormulas: formulas);
    }
}
