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
    public void NativeNullCheckShortCircuitsBeforeChoosingTheAlternateAmount(bool separateCheck) {
        var foreign = Reference("Items.Foreign", 0, 2);
        const string nullCheck = "IsNull({Items.Foreign})";
        string test = separateCheck ? "{@MissingForeign}" : nullCheck;
        byte[] total = Calculated("Total", $"If ({test} <> True) And {{Items.Foreign}} <> 0 Then {{Items.Foreign}} Else {{Items.Code}}",
            CrystalSavedFieldType.Number, hasFormula: separateCheck, hasField: true,
            [foreign, Reference("Items.Code", 0, 0), .. separateCheck ? new[] { Reference("@MissingForeign", 1, 7) } : []]);
        byte[] formulas = separateCheck ? [.. BooleanFormula("MissingForeign", nullCheck, foreign), .. total] : total;
        byte[] content = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: formulas,
                extraFields: Field("Foreign", CrystalSavedFieldType.Number)),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false, pageHeight: 3400,
                displayedDetail: ("@Total", separateCheck ? 8 : 7, true, null))];
        using var source = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(content)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Foreign", typeof(double));
        rows.Rows.Add(42d, "Foreign amount", -11.5d);
        rows.Rows.Add(43d, "Zero foreign amount", 0d);
        rows.Rows.Add(44d, "Missing foreign amount", DBNull.Value);
        rows.Rows.Add(DBNull.Value, "Missing fallback", 0d);
        rows.Rows.Add(DBNull.Value, "Unused fallback", 12d);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 9);

        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(new[] { "-11.50", "43.00", "44.00", "", "12.00" },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(text => text.Value));
        Assert.True(Assert.Single(result.Tables).Rows[2].IsNull("Items.Foreign"));
    }
}
