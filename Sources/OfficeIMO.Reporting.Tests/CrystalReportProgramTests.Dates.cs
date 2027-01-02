using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CrystalTransitFormulasUseCalendarDatesAndKeepMissingValuesDistinctFromZero() {
        const string delivered = "Items.Delivered";
        const string collected = "Items.Collected";
        byte[] fields = [.. Field("Delivered", CrystalSavedFieldType.Date), .. Field("Collected", CrystalSavedFieldType.Date)];
        byte[] formulas = [
            .. Calculated("Transit", "Truncate(CDbl(Abs({Items.Delivered} - {Items.Collected})))",
                CrystalSavedFieldType.Number, false, true, [Reference(delivered, 0, 2), Reference(collected, 0, 3)]),
            .. Calculated("Absolute cost", "Abs(CDbl({Items.Code}))", CrystalSavedFieldType.Number,
                false, true, [Reference("Items.Code", 0, 0)]),
            .. Calculated("Whole cost", "Truncate({Items.Code})", CrystalSavedFieldType.Number,
                false, true, [Reference("Items.Code", 0, 0)]),
            .. Calculated("Whole cost label", "ToText(Truncate({Items.Code}), '#')", CrystalSavedFieldType.String,
                false, true, [Reference("Items.Code", 0, 0)])
        ];
        byte[] selection = Formula("Record Selection", 1, "not IsNull ({Items.Delivered})",
            dependency: Reference(delivered, 0, 2), flags: [0, 0, 1, .. new byte[16]]);
        var native = Compile([.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(extraFormulas: formulas, codeType: CrystalSavedFieldType.Number,
                extraFields: fields, recordSelection: selection)], promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add(delivered, typeof(DateTime));
        rows.Columns.Add(collected, typeof(DateTime));
        var leap = new DateTime(2024, 2, 29);
        rows.Rows.Add(-12.875, "Forward", leap.AddDays(1), leap.AddDays(-1).AddHours(23));
        rows.Rows.Add(7.5, "Reverse", leap.AddDays(-1), leap.AddDays(1));
        rows.Rows.Add(DBNull.Value, "Same day", leap, leap.AddHours(19));
        rows.Rows.Add(-.5, "Missing pickup", leap, DBNull.Value);
        rows.Rows.Add(100d, "Missing delivery", DBNull.Value, leap);
        var columns = new[] { 7, 8, 9, 10 }.Select((ordinal, index) => new ReportTextItem(new(index * 64, 0, 62, 16),
            [native.ComputedFields[ordinal].Expression!], 9)).ToArray();
        var detail = new ReportPositionedBandItem(new(0, 0, 0, 20), columns, detailDataset: "Records");
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [native.Dataset], [
            new ReportSection(300, 450, 15, 15, 15, 15, 20, [detail], new ReportPageBands([], [], []), UseStandardFontMetrics: true)
        ], CultureInfo.GetCultureInfo("en-US"), parameters: native.Parameters);
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        Assert.Equal(new object?[] { 2d, 12.875d, -12d, "-12", 2d, 7.5d, 7d, "7", 0d, null, null, null, null, .5d, 0d, "0" },
            page.Items.OfType<PlacedReportText>().Select(text => text.ScalarValue));

        using var exported = new MemoryStream();
        ReportResultExports.SaveRdl(definition, exported, OfficeLossPolicy.Report);
        XNamespace rdl = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";
        var document = XDocument.Load(exported);
        var filtered = Assert.Single(document.Descendants(rdl + "FilterExpression"));
        Assert.Equal("=Not IsNothing(Fields!Items_Delivered.Value)", filtered.Value);
        var expressions = document.Descendants(rdl + "TextRun").Select(run => run.Element(rdl + "Value")!.Value).ToArray();
        Assert.Contains(expressions, expression => expression.Contains(".Date.Subtract(", StringComparison.Ordinal)
            && expression.Contains("System.Math.Abs", StringComparison.Ordinal)
            && expression.Contains("System.Math.Truncate", StringComparison.Ordinal)
            && expression.Contains("Fields!Items_Collected.Value", StringComparison.Ordinal));
        Assert.Contains(expressions, expression => expression.Contains("Fields!Items_Code.Value", StringComparison.Ordinal)
            && expression.Contains("System.Math.Abs", StringComparison.Ordinal)
            && !expression.Contains("System.Math.Truncate", StringComparison.Ordinal));
        Assert.Contains(expressions, expression => expression.Contains("System.Math.Truncate", StringComparison.Ordinal)
            && expression.Contains(".ToString(\"0\"", StringComparison.Ordinal));
    }

    [Fact]
    public void CrystalFourteenDateDetailUsesTheSystemShortDateFormat() {
        byte[] dateStyle = [2, 1, 0, 0, 2, 1, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, 47, 0,
            0, 0, 0, 2, 47, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0];
        using var source = BlankSectionReport([.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(extraFields: Field("DisplayDate", CrystalSavedFieldType.Date)),
            .. ConditionalDetailLayout(-1, -1, displayedField: ("Items.DisplayDate", 0, 2), dateStyle: dateStyle, dateTimeOrder: 0)]);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var table = new DataTable();
        table.Columns.Add("Items.Code", typeof(short));
        table.Columns.Add("Items.Label", typeof(string));
        table.Columns.Add("Items.DisplayDate", typeof(DateTime));
        var date = new DateTime(2026, 12, 3, 10, 15, 0);
        table.Rows.Add((short)7, "Item", date);
        var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
        culture.DateTimeFormat.ShortDatePattern = "dd.MM.yyyy";
        var options = new ReportData { Culture = culture, Tables = { ["Records"] = table } };
        options.Parameters.Set("LanguageCode", 11d);
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        var text = Assert.Single(page.Items.OfType<PlacedReportText>());
        Assert.Equal("03.12.2026", text.Value);
        Assert.Equal(date, text.ScalarValue);
    }

    [Fact]
    public void MarkedClockFieldsUseTheRunInstantForDateTimeAndNumericResults() {
        var formulas = new[] {
            Calculated("Stamp", "CurrentDateTime", CrystalSavedFieldType.DateTime, false, false, [], currentDate: true),
            Calculated("Hour of day", "Hour(CurrentTime)", CrystalSavedFieldType.Number, false, false, [], currentDate: true),
            Calculated("Seconds", "Formula = Timer", CrystalSavedFieldType.Number, false, false, [], currentDate: true, basicSyntax: true)
        };
        var program = Compile(DeclarativeDefinition(extraFormulas: formulas.SelectMany(field => field).ToArray()), promptLength: 16);
        var instant = new DateTime(2026, 2, 1, 21, 12, 3);
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000, printDate: instant);
        Assert.Equal(instant, program.ComputedFields[7].Expression!.Evaluate(scope, default));
        Assert.Equal(21d, program.ComputedFields[8].Expression!.Evaluate(scope, default));
        Assert.Equal(instant.TimeOfDay.TotalSeconds, program.ComputedFields[9].Expression!.Evaluate(scope, default));
    }

    [Fact]
    public void RelativeDateRangesUseTheSuppliedPrintDateAndCountBothEndpoints() {
        var formula = Calculated("Period",
            "If Date(2024,2,29) In Last7Days And Date(2024,2,28) In Aged0To30Days Then 'current' Else 'other'",
            CrystalSavedFieldType.String, false, false, [], currentDate: true);
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16);
        object? Evaluate(DateTime? date) => compiled.ComputedFields[7].Expression!.Evaluate(
            ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000, printDate: date), default);
        Assert.Equal("current", Evaluate(new DateTime(2024, 3, 6, 23, 59, 59)));
        Assert.Equal("other", Evaluate(new DateTime(2024, 3, 7)));
        Assert.Equal("REPORT_PRINT_DATE_MISSING", Assert.Throws<ReportException>(() => Evaluate(null)).Code);
    }

    [Theory]
    [InlineData("Hour(Time(-.2))", 19)]
    [InlineData("Hour(TimeSerial(1,-180,0))", 22)]
    [InlineData("Day(DateSerial(2024,3,0))", 29)]
    [InlineData("DateDiff('m', Date(2024,1,1), Date(2023,12,31))", -1)]
    [InlineData("DateDiff('ww', Date(2024,1,1), Date(2024,1,7))", 1)]
    [InlineData("DatePart('q', CDate('2024-06-30'))", 2)]
    public void CalendarFunctionsHonorSerialAndIntervalBoundaries(string source, int expected) {
        var formula = Calculated("Period", source, CrystalSavedFieldType.Number, false, false, []);
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16);
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        Assert.Equal((double)expected, compiled.ComputedFields[7].Expression!.Evaluate(scope, default));
    }

    [Theory]
    [InlineData("2025,2,29,0,0,0")]
    [InlineData("2024,2,29,24,0,0")]
    [InlineData("2024,2,29,0,-1,0")]
    [InlineData("2024,2,29,0,0,60")]
    public void InvalidDateTimeLiteralsFailDuringImport(string arguments) {
        var formula = Calculated("Invalid date", $"DateTime({arguments})", CrystalSavedFieldType.DateTime, false, false, []);
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() =>
            Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16)).Code);
    }

    [Fact]
    public void DatesOutsideTheSelectedCalendarFailWithTheFormulaLocation() {
        var formulas = new byte[][] {
            Calculated("Historical", "Date(1800,1,1)", CrystalSavedFieldType.Date, false, false, []),
            Calculated("Display", "ToText(Date(1800,1,1))", CrystalSavedFieldType.String, false, false, [])
        };
        var program = Compile(DeclarativeDefinition(extraFormulas: formulas.SelectMany(f => f).ToArray()), promptLength: 16);
        var culture = new CultureInfo("ar-SA", useUserOverride: false);
        culture.DateTimeFormat.Calendar = new UmAlQuraCalendar();
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), culture, 1000);
        var formula = program.ComputedFields[8].Expression!;
        var failure = Assert.Throws<ReportException>(() => formula.Evaluate(scope, default));
        Assert.Equal("REPORT_DATE_CALENDAR", failure.Code);
        Assert.Equal("Display", failure.Location);
        Assert.IsType<ArgumentOutOfRangeException>(failure.InnerException);
        var date = program.ComputedFields[7].Expression!;
        foreach (string? format in new string?[] { null, "d" }) {
            var text = new ReportTextItem(new ReportRectangle(0, 0, 100, 20), [date], 10, numberFormat: format);
            var error = Assert.Throws<ReportException>(() => text.Measure(scope, 100, 20, default).ToArray());
            Assert.Equal("REPORT_DATE_CALENDAR", error.Code);
            Assert.Equal(date.Source, error.Location);
        }
    }

    [Fact]
    public void DateTimeLiteralsCrossMidnightAndProjectedDatesUseReportCulture() {
        byte[] formulas = [
            .. Calculated("Days", "100 + DateDiff('d',DateTime(2024,2,29,23,59,59),DateTime(2024,3,1,0,0,0))",
                CrystalSavedFieldType.Number, false, false, []),
            .. Calculated("Short date", "ToText(Date({Items.Arrived}))", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Arrived", 0, 2)])
        ];
        var program = Compile(DeclarativeDefinition(extraFormulas: formulas,
            extraFields: Field("Arrived", CrystalSavedFieldType.DateTime)), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Arrived", typeof(DateTime));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo("de-DE"), 1000);
        var detail = scope.WithRecord(rows.Rows.Add(new DateTime(2024, 2, 29, 23, 59, 59)));
        Assert.Equal(101d, program.ComputedFields[7].Expression!.Evaluate(scope, default));
        Assert.Equal("29.02.2024", program.ComputedFields[8].Expression!.Evaluate(detail, default));
        Assert.Null(program.ComputedFields[8].Expression!.Evaluate(scope.WithRecord(rows.Rows.Add(DBNull.Value)), default));
    }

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
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [compiled.Dataset], [section],
            CultureInfo.InvariantCulture, parameters: compiled.Parameters);
        var plan = definition.Compile(ReportOutputs.Pdf);
        var run = new ReportData {
            PrintDate = new DateTimeOffset(2026, 12, 3, 23, 30, 0, TimeSpan.Zero),
            TimeZone = TimeZoneInfo.CreateCustomTimeZone("Test +02", TimeSpan.FromHours(2), "Test +02", "Test +02")
        };
        run.Tables["Records"] = rows;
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
    public void CrystalDateParameterAliasesExportWithCalendarDaySemantics() {
        const string cutoff = "Cutoff day";
        byte[] formulas = [
            .. Calculated("Cutoff", "{?Cutoff day}", CrystalSavedFieldType.Date, false, false, [Reference("?Cutoff day", 5, 1)]),
            .. Calculated("Used cutoff", "({@Cutoff})", CrystalSavedFieldType.Date, false, false, [Reference("@Cutoff", 1, 7)])
        ];
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formulas, additionalParameter: DateParameter(cutoff, 1),
            codeType: CrystalSavedFieldType.Number), promptLength: 16);
        var dateText = new ReportTextItem(new ReportRectangle(0, 0, 150, 16), [compiled.ComputedFields[8].Expression!],
            10, numberFormat: "yyyy-MM-dd HH:mm:ss");
        var detail = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 20), [dateText], detailDataset: "Records");
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [compiled.Dataset], [
            new ReportSection(300, 450, 15, 15, 15, 15, 20, [detail],
                new ReportPageBands([], [], []), UseStandardFontMetrics: true)
        ], CultureInfo.GetCultureInfo("en-US"), parameters: compiled.Parameters);
        using var output = new MemoryStream();
        ReportResultExports.SaveRdl(definition, output, OfficeLossPolicy.Report);

        XNamespace rdl = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";
        var rdlReport = XDocument.Load(output);
        var dateParameter = Assert.Single(rdlReport.Descendants(rdl + "ReportParameter"),
            declaration => declaration.Element(rdl + "Prompt")?.Value == cutoff);
        Assert.Equal("DateTime", dateParameter.Element(rdl + "DataType")?.Value);
        string alias = (string)dateParameter.Attribute("Name")!;
        Assert.Equal("Cutoff_day", alias);
        var run = Assert.Single(rdlReport.Descendants(rdl + "TextRun"));
        Assert.Equal($"=CDate(Parameters!{alias}.Value).Date", run.Element(rdl + "Value")?.Value);
        Assert.Equal("yyyy-MM-dd HH:mm:ss", run.Element(rdl + "Style")?.Element(rdl + "Format")?.Value);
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
