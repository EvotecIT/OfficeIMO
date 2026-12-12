using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void ConstantFormulaValidatesTheRetainedDatabaseSlotWithoutReadingItsValue() {
        byte[] Source(int ordinal) => DeclarativeDefinition(extraFormulas: Calculated("Fixed",
            "ToText(1.005, 2)", CrystalSavedFieldType.String, false, true, [Reference("Items.Code", 0, ordinal)]));
        var compiled = Compile(Source(0), promptLength: 16);
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo("en-US"), 1000);
        Assert.Equal("1.01", compiled.ComputedFields[7].Expression!.Evaluate(scope, default));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() => Compile(Source(1), promptLength: 16)).Code);
    }

    [Fact]
    public void NumberTextRetainsSignificantDigitsInPrintedAmounts() {
        var formula = Calculated("Amount", "ToText({Items.Code}, 2)", CrystalSavedFieldType.String,
            false, true, [Reference("Items.Code", 0, 0)]);
        using var source = BlankSectionReport([
            .. DeclarativeDefinition(extraFormulas: formula, codeType: CrystalSavedFieldType.Number),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, displayedDetail: ("@Amount", 7, false, null))]);
        var definition = CrystalReportImport.LoadReport(source, [], false, 200).Definition;
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(12345678901234.25d, "A");
        rows.Rows.Add(1234567890123456d, "B");
        rows.Rows.Add(6000000000000002d, "C");
        rows.Rows.Add(1.005d, "D");
        var options = new ReportRunOptions { Culture = CultureInfo.GetCultureInfo("en-US") };
        options.SetData("Records", rows);
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new[] { "12,345,678,901,234.25", "1,234,567,890,123,456.00", "6,000,000,000,000,002.00", "1.01" },
            result.Pages.SelectMany(p => p.Items).OfType<PlacedReportText>().Select(t => t.Value));
    }

    [Fact]
    public void CalendarDateComparisonIgnoresTimeOfDayAndPreservesMissingValues() {
        var formula = Calculated("Day", "If {Items.Delivered} = Date(2024,2,29) Then 1 Else 0",
            CrystalSavedFieldType.Number, false, true, [Reference("Items.Delivered", 0, 2)]);
        using var source = BlankSectionReport([.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(extraFormulas: formula, extraFields: Field("Delivered", CrystalSavedFieldType.Date)),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, displayedDetail: ("@Day", 7, true, null))]);
        var definition = CrystalReportImport.LoadReport(source, [], false, 200).Definition;
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Delivered", typeof(DateTime));
        var day = new DateTime(2024, 2, 29);
        foreach (object value in new object[] { day, day.AddHours(12), day.AddDays(1), DBNull.Value }) {
            rows.Rows.Add((short)1, "A", value);
        }
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new object?[] { 1d, 1d, 0d, null },
            result.Pages.SelectMany(p => p.Items).OfType<PlacedReportText>().Select(t => t.ScalarValue));
        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(XDocument.Load(rdl).Descendants(), element => element.Name.LocalName == "Value"
            && element.Value.Contains("Fields!Items_Delivered.Value") && element.Value.Contains(").Date"));
    }

    [Theory]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    [InlineData(double.NegativeInfinity)]
    public void NumericSelectionRejectsNonFiniteFieldBeforeItCanChangeMembership(double invalid) {
        var selection = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(2), Reference("Items.Code", 0, 0), Reference("?LanguageCode", 5, 0),
            FormulaSource("{Items.Code} >= {?LanguageCode}"), [1], [0, 0, 1, .. new byte[7], 1, .. new byte[8]]), new byte[4]);
        using var source = BlankSectionReport(DeclarativeDefinition(recordSelection: selection, codeType: CrystalSavedFieldType.Number));
        var definition = CrystalReportImport.LoadReport(source, [], false, 200).Definition;
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        foreach (object value in new object[] { 12d, 10d, DBNull.Value }) rows.Rows.Add(value, "A");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.TabularXlsx);
        Assert.Equal(12d, Assert.Single(Assert.Single(plan.Prepare(options).Run().Tables).Rows.Cast<DataRow>())[0]);
        rows.Rows.Add(invalid, "B");
        var error = Assert.Throws<ReportException>(() => plan.Prepare(options).Run());
        Assert.Equal("CRYSTAL_FORMULA_RANGE", error.Code);
        Assert.Equal("Items.Code", error.Location);
    }
}
