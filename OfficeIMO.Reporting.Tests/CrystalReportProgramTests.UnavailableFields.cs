using System.Data;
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
        options.Data.Add("Records", rows);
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
