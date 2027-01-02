using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(1580)]
    [InlineData(134)]
    public void SqlDateDifferencePreservesCalendarDaysAndRejectsClippedPdfValues(int width) {
        var definition = ReadDateDifference(width: width);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Start", typeof(DateTime));
        rows.Columns.Add("Items.End", typeof(DateTime));
        var start = new DateTime(2024, 2, 28);
        var end = new DateTime(2024, 3, 1);
        rows.Rows.Add(1d, "A", start, end);
        rows.Rows.Add(2d, "B", end, start);
        rows.Rows.Add(3d, "C", start, DBNull.Value);
        rows.Rows.Add(4d, "D", start, start);
        var options = new ReportData { Culture = System.Globalization.CultureInfo.InvariantCulture };
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.ExcelData | ReportOutputs.Pdf).Prepare(options).Run();

        Assert.Equal(4, result.EvaluatedRecords["Records"].Table.Columns.Count);
        Assert.Equal(new[] { "2", "-2", "0" }, Assert.Single(result.Pages).Items.OfType<PlacedReportText>()
            .Select(text => text.Value).Where(value => value.Length > 0));
        using var pdf = new MemoryStream();
        if (width == 134) {
            var issue = Assert.Throws<ReportException>(() => result.SaveAsPdf(pdf));
            Assert.Equal("REPORT_PDF_LAYOUT", issue.Code);
            return;
        }
        result.SaveAsPdf(pdf);
        using var rendered = OfficeIMO.Pdf.PdfDocument.Load(pdf.ToArray());
        Assert.Contains("-2", rendered.ExtractText());
    }

    [Theory]
    [InlineData("(\"Items\".\"Start\" - \"Items\".\"End\")")]
    [InlineData("(\"Items\".\"End\" + \"Items\".\"Start\")")]
    [InlineData(DaySubtraction + " or 1=1")]
    [InlineData(DaySubtraction, 2)]
    [InlineData(DaySubtraction, 3, true)]
    public void SqlDateDifferenceRejectsMismatchedSourceOrBindings(string expression, int endIndex = 3, bool timestamp = false) {
        var issue = Assert.Throws<ReportException>(() => ReadDateDifference(expression, endIndex, timestamp));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
    }

    [Theory]
    [InlineData("%Wrong", 1)]
    [InlineData("%Days", 0)]
    public void SqlDateDifferenceRequiresBothTheDeclaredNameAndSlot(string displayName, int slot) {
        var issue = Assert.Throws<ReportException>(() => ReadDateDifference(displayName: displayName, slot: slot));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", issue.Code);
    }

    [Fact]
    public void SqlDateDifferenceExportsBothCalendarOperandsToEditableRdl() {
        using var output = new MemoryStream();
        ReportResultExports.SaveRdl(ReadDateDifference(), output, OfficeLossPolicy.Report);
        XNamespace rdl = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";
        var value = Assert.Single(XDocument.Load(output).Descendants(rdl + "Value"),
            item => item.Value.Contains(".Date.Subtract(", StringComparison.Ordinal)).Value;
        Assert.Contains("Fields!Items_End.Value", value);
        Assert.Contains("Fields!Items_Start.Value", value);
    }

    [Fact]
    public void SqlDateDifferenceCannotUseListPositionInPlaceOfDeclarationOrdinal() {
        var failure = Assert.Throws<ReportException>(() => ReadDateDifference(reorderedCatalog: true));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
    }

    private const string DaySubtraction = "(\"Items\".\"End\" - \"Items\".\"Start\")";

    private static byte[] DayExpression(string source, int end, int start) =>
        Record(0x0081, Record(0x0071, Name("Days"), [4, 0, 4, 0, 0, 0, 1, 0, 0, 0, 0, 4]),
            Name(source), Word(1), Word(2), Reference("Items.End", 0, end), Reference("Items.Start", 0, start));

    private static ReportDocument ReadDateDifference(string source = DaySubtraction, int endIndex = 3,
        bool timestamp = false, string displayName = "%Days", int slot = 1, int width = 1580, bool reorderedCatalog = false) {
        byte[] data = [.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFields: [
                .. Field("Start", CrystalSavedFieldType.Date), .. Field("End", timestamp ? CrystalSavedFieldType.DateTime : CrystalSavedFieldType.Date)]),
            .. SqlExpressionDeclaration("Empty", "", emptyString: true),
            .. DayExpression(source, reorderedCatalog ? 2 : endIndex, reorderedCatalog ? 3 : 2)];
        var limits = new LegacyImportLimits();
        IReadOnlyList<CrystalDatabaseField> fields = reorderedCatalog
            ? ReadReorderedDates(data, limits).Fields : CrystalDatabaseField.ReadPushedFields(data, limits, default);
        var compiled = CrystalReportProgram.Read(data, fields, 16, limits, default);
        byte[] number = Record(0x00f8, Word(0), [1], Word(0), Word(1), Word(0), [11, 0], Word(0),
            [0], Name(","), Name("."), Name(""), Word(0), new byte[4], Name("<Default Format>"));
        var layout = RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, pageHeight: 4200,
            detailObject: StandaloneGroupName(displayName, 10, slot, number, width: width));
        return CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
    }

    private static CrystalSavedIndexCatalog ReadReorderedDates(byte[] data, LegacyImportLimits limits) {
        static byte[] Column(string name, int ordinal, int offset) => Saved(7, Saved(0x41,
            Saved(0x40, Reference(name, 0, ordinal), Word(ordinal)), Word(0), Word(offset)));
        byte[] directory = Saved(0x2d, Word(25), new byte[4], Dword(1), new byte[12], Dword(3),
            new byte[26], Dword(24), new byte[32], Word(1), new byte[6],
            Saved(0x6d, Dword(1), Dword(25), Dword(0), Dword(24), Word(3), Dword(17), Dword(8), Dword(17)));
        return CrystalSavedIndexCatalog.Read(data, [.. Column("Items.Code", 0, 1), .. Column("Items.Label", 1, 9),
            .. Column("Items.End", 3, 17), .. Column("Items.Start", 2, 21), .. directory], limits, default);
    }

    [Fact]
    public void UnusedNativeSqlExpressionDeclarationsLeaveApplicationDataAndGroupOutputIntact() {
        var report = ReadGroupCaption(inHeader: true, extraProgram: [
            .. Field("Amount", CrystalSavedFieldType.Currency), .. CurrencySummary("Accounts.Amount", 1, inGroup: true),
            .. SqlExpressionDeclaration("Projected amount", "`Accounts`.`Amount`"),
            .. SqlExpressionDeclaration("Unused placeholder", "", emptyString: true)
        ]);
        using var rows = new DataTable();
        rows.Columns.Add("Accounts.Region", typeof(string));
        rows.Columns.Add("Accounts.Amount", typeof(decimal));
        rows.Rows.Add("North", 70.50m);
        rows.Rows.Add("North", 22.25m);
        var result = report.Compile(ReportOutputs.ExcelData | ReportOutputs.Pdf).Prepare(new ReportData {
            Tables = { ["Records"] = rows }
        }).Run();

        var records = result.EvaluatedRecords["Records"];
        Assert.Equal(new[] { "Accounts.Region", "Accounts.Amount" }, records.Table.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
        Assert.Equal(new[] { 70.50m, 22.25m }, records.Table.Rows.Cast<DataRow>().Select(row => Assert.IsType<decimal>(row[1])));
        Assert.Equal(92.75m, Assert.IsType<decimal>(Assert.Single(records.Groups).Summaries[0]));
        Assert.Equal("Totals for North:\t", Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>()).Value);
    }

    [Theory]
    [InlineData("`Accounts`.`Amount` + 5", 0, "SQL expression projection")]
    [InlineData("`Accounts`.`Other`", 0, "SQL expression projection")]
    [InlineData("`Accounts`.`Amount`", 1, "SQL expression dependencies")]
    public void NativeSqlExpressionDeclarationRejectsUnqualifiedSources(string expression, int dependencies, string message) {
        var issue = Assert.Throws<ReportException>(() => ReadGroupCaption(inHeader: true, extraProgram: [
            .. Field("Amount", CrystalSavedFieldType.Currency), .. CurrencySummary("Accounts.Amount", 1, inGroup: true),
            .. SqlExpressionDeclaration("Projected amount", expression, dependencies: dependencies)
        ]));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
        Assert.Contains(message, issue.Message);
    }

    [Fact]
    public void NativeSqlExpressionDeclarationRejectsAnAmbiguousDottedTableName() {
        var issue = Assert.Throws<ReportException>(() => ReadGroupCaption(inHeader: true, extraProgram: [
            .. Field("Totals.Amount", CrystalSavedFieldType.Currency), .. CurrencySummary("Accounts.Totals.Amount", 1, inGroup: true),
            .. SqlExpressionDeclaration("Projected amount", "`Accounts.Totals`.`Amount`")
        ]));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
        Assert.Contains("SQL expression projection", issue.Message);
    }

    private static byte[] SqlExpressionDeclaration(string name, string expression, bool emptyString = false, int dependencies = 0) =>
        Record(0x0081, Record(0x0071, Name(name), emptyString
            ? [11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]
            : [7, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]), Name(expression), Word(0), Word(dependencies),
            dependencies == 0 ? [] : Reference("Accounts.Amount", 0, 1));
}
