using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CrystalDateParametersAndLocalPrintDateDriveCalendarDayBuckets() {
        byte[] formulas = [
            .. Calculated("Aging date", "If ({?Cutoff} = Date(9999,12,31)) Then CurrentDate Else {?Cutoff}",
                CrystalSavedFieldType.Date, false, false, [Reference("?Cutoff", 5, 1)], fieldEvaluation: true, currentDate: true),
            .. Calculated("Selected date", "Switch({Items.Label} = 'Document', {Items.InvoiceDate}, {Items.Label} = 'Posting', {Items.PostingDate}, True, {Items.DueDate})",
                CrystalSavedFieldType.DateTime, false, true, [Reference("Items.Label", 0, 1), Reference("Items.InvoiceDate", 0, 2),
                    Reference("Items.PostingDate", 0, 3), Reference("Items.DueDate", 0, 4)], fieldEvaluation: true),
            .. Calculated("Forward bucket", "If (((DateDiff('d', {@Aging date}, {@Selected date})) <= 30) And ((DateDiff('d', {@Aging date}, {@Selected date})) > 0)) Then {Items.Code}",
                CrystalSavedFieldType.Number, true, true, [Reference("@Aging date", 1, 7), Reference("@Selected date", 1, 8), Reference("Items.Code", 0, 0)]),
            .. Calculated("Cutoff alias", "{?Cutoff}", CrystalSavedFieldType.Date, false, false, [Reference("?Cutoff", 5, 1)])
        ];
        byte[] fields = [.. Field("InvoiceDate", CrystalSavedFieldType.DateTime), .. Field("PostingDate", CrystalSavedFieldType.DateTime),
            .. Field("DueDate", CrystalSavedFieldType.DateTime)];
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formulas, additionalParameter: DateParameter("Cutoff", 1),
            codeType: CrystalSavedFieldType.Number, extraFields: fields), promptLength: 16);
        Assert.Equal(typeof(DateTime), compiled.Parameters[1].ValueType);
        Assert.True(compiled.ParameterBindings[1].IsCommand);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.InvoiceDate", typeof(DateTime));
        rows.Columns.Add("Items.PostingDate", typeof(DateTime));
        rows.Columns.Add("Items.DueDate", typeof(DateTime));
        var localDay = new DateTime(2026, 12, 4);
        var next = localDay.AddDays(1);
        rows.Rows.Add(11.25d, "Document", next, localDay, localDay);
        rows.Rows.Add(22.5d, "Posting", next, localDay.AddHours(23), next);
        rows.Rows.Add(33.75d, "Due", next, next, localDay.AddDays(-1));
        rows.Rows.Add(44d, "Document", next, DBNull.Value, localDay);
        var items = new[] { 9, 10 }.Select((ordinal, index) => new ReportTextItem(new ReportRectangle(0, index * 16, 150, 16),
            [compiled.ComputedFields[ordinal].Expression!], 10)).ToArray();
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 40), items, detailDataset: "Records");
        var section = new ReportSection(300, 450, 15, 15, 15, 15, 40, [band], UseStandardFontMetrics: true);
        var definition = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [compiled.Dataset], [section],
            CultureInfo.InvariantCulture, parameters: compiled.Parameters);
        var plan = definition.Compile(ReportOutputs.Pdf);
        var run = new ReportRunOptions {
            PrintDate = new DateTimeOffset(2026, 12, 3, 23, 30, 0, TimeSpan.Zero),
            TimeZone = TimeZoneInfo.CreateCustomTimeZone("Test +02", TimeSpan.FromHours(2), "Test +02", "Test +02")
        };
        run.Data.Add("Records", rows);
        run.Parameters.Set("LanguageCode", 11d);
        var sentinel = new DateTime(9999, 12, 31);
        run.Parameters.Set("Cutoff", sentinel);

        Assert.Equal(new object?[] { 11.25d, sentinel, 0d, sentinel, 0d, sentinel, null, sentinel }, Values());
        run.PrintDate = null;
        Assert.Equal("REPORT_PRINT_DATE_MISSING", Assert.Throws<ReportException>(() => Values()).Code);
        run.Parameters.Set("Cutoff", localDay.AddHours(17));
        Assert.Equal(new object?[] { 11.25d, localDay, 0d, localDay, 0d, localDay, null, localDay }, Values());

        object?[] Values() => plan.Prepare(run).Run().Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
            .Select(text => text.ScalarValue).ToArray();
    }

    [Fact]
    public void CrystalDateFormulasValidateCurrentDateMetadataAndBranchTypes() {
        var unmarked = Calculated("Unmarked", "CurrentDate", CrystalSavedFieldType.Date, false, false, []);
        var mixed = Calculated("Mixed", "If {Items.Label} = 'A' Then Date(2026,12,3) Else {Items.Date}",
            CrystalSavedFieldType.Date, false, true, [Reference("Items.Label", 0, 1), Reference("Items.Date", 0, 2)]);
        byte[] fields = Field("Date", CrystalSavedFieldType.DateTime);

        var missingFlag = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: unmarked), promptLength: 16));
        var mixedTypes = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: mixed, extraFields: fields), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", missingFlag.Code);
        Assert.Contains("native formula attributes", missingFlag.Message);
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", mixedTypes.Code);
        Assert.Contains("different types", mixedTypes.Message);
    }

    private static byte[] DateParameter(string name, int ordinal) {
        byte[] parameter = Record(0x007a, Record(0x0071, Name(name), [9, 0, 4, 0, 0, 0, 1, 0, 0, 0, 0, 4]),
            Word(ordinal), Name(name), Word(0), Reference(string.Empty, 0, 0xffff), [9], Word(0), Word(0),
            new byte[16], [0, 0, 0, 1, 0], Enumerable.Repeat(byte.MaxValue, 32).ToArray(),
            [2, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0], Name(name), new byte[8],
            [0], Name(string.Empty), Name("crobj://{11111111-2222-3333-4444-555555555555}"), new byte[4]);
        parameter[3] = 1;
        return parameter;
    }
}
