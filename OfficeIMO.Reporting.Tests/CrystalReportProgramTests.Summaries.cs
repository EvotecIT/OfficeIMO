using System.Data;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CrystalCalculatedSummariesUseAllSelectedRecordsAcrossPages() {
        byte[] layout = RecordScopedPageLayout("@Total", 7, "Sum of @Credit", 2, 0, numericFurniture: true);
        byte[] source = [.. CalculatedSummaryDefinition(), .. Sort("Items.Code", 0, direction: 1), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default);
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.DataJson);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1000d, "Ignore", 800d);
        rows.Rows.Add(9d, "Use", 1.75d);
        rows.Rows.Add(15d, "Use", DBNull.Value);
        rows.Rows.Add(1d, "Use", 2.5d);
        rows.Rows.Add(2d, "Use", .25d);

        var prepared = Prepare(rows);
        var output = prepared.Run();
        Assert.Collection(output.Pages,
            first => Assert.Equal(new object?[] { 7.5d, "Use", "Use" }, Scalars(first)),
            second => Assert.Equal(new object?[] { 7.5d, "Use", "Use" }, Scalars(second)),
            last => Assert.Equal(new object?[] { 7.5d, 4.5d }, Scalars(last)));
        using var data = new MemoryStream();
        output.SaveAsDataJson(data);
        Assert.Contains("\"field\":\"@Credit\",\"operation\":\"sum\",\"type\":\"double\",\"value\":4.5", Encoding.UTF8.GetString(data.ToArray()));

        using var single = rows.Clone();
        single.Rows.Add(3d, "Use", 1d);
        Assert.Equal(new object?[] { 2d, "Use", 1d }, Scalars(Assert.Single(Prepare(single).Run().Pages)));
        Assert.Equal(new object?[] { 2d, "Use", 0d }, Scalars(Assert.Single(Prepare(single, 5).Run().Pages)));
        Assert.Equal(Scalars(output.Pages[0]), Scalars(prepared.Run().Pages[0]));

        using var missing = rows.Clone();
        missing.Rows.Add(3d, "Use", DBNull.Value);
        Assert.Equal(new object?[] { null, "Use", null }, Scalars(Assert.Single(Prepare(missing).Run().Pages)));
        using var filtered = rows.Clone();
        filtered.ImportRow(rows.Rows[0]);
        Assert.Equal(new object?[] { null, null }, Scalars(Assert.Single(Prepare(filtered).Run().Pages)));

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_RANGE");
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CALCULATED_SUM_ORDER"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        XDocument exported = XDocument.Load(rdl);
        XNamespace ns = exported.Root!.Name.Namespace;
        var aggregates = exported.Descendants(ns + "TextRun").Elements(ns + "Value")
            .Select(value => value.Value).Where(value => value.StartsWith("=Sum(", StringComparison.Ordinal)).ToArray();
        Assert.Equal(2, aggregates.Length);
        Assert.All(aggregates, aggregate => Assert.EndsWith(", \"Records\")", aggregate));
        Assert.Contains("Fields!Items_Code.Value", aggregates[0]);
        Assert.Contains("CDate(Parameters!PrintDate.Value).Date", aggregates[1]);
        Assert.Equal("DateTime", Assert.Single(exported.Descendants(ns + "ReportParameter"),
            parameter => (string?)parameter.Attribute("Name") == "PrintDate").Element(ns + "DataType")?.Value);

        PreparedReport Prepare(DataTable input, int day = 4) {
            var options = new ReportRunOptions { PrintDate = new DateTimeOffset(2026, 12, day, 0, 0, 0, TimeSpan.Zero) };
            options.Parameters.Set("LanguageCode", 11d);
            options.Data.Add("Records", input);
            return plan.Prepare(options);
        }

        static object?[] Scalars(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(text => text.ScalarValue).ToArray();
    }

    [Fact]
    public void CrystalCalculatedSummariesUseGroupedOrderForBothNativeForms() {
        var program = Compile(CalculatedSummaryDefinition(), promptLength: 16);
        var execution = new ReportRecordExecution(null, new ReportRecordGroup("Items.Label", StringComparer.Ordinal), program.Summaries);
        var dataset = program.Dataset with { Execution = execution };
        var implicitSum = program.ComputedFields[7].Expression!;
        var standaloneSum = new CrystalStaticExpression("Sum of @Credit", scope => scope.RecordSummary(dataset.Name, 0));
        var items = new[] { implicitSum, standaloneSum }.Select((sum, index) =>
            new ReportTextItem(new ReportRectangle(80 * index, 0, 70, 14), [sum], 10, numberFormat: "F2")).ToArray();
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 20), items);
        var section = new ReportSection(200, 80, 5, 5, 5, 5, 20, [band]);
        var definition = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [dataset], [section],
            CultureInfo.InvariantCulture, parameters: program.Parameters);
        using var rows = new DataTable();
        foreach (var field in dataset.FieldTypes!) rows.Columns.Add(field.Key, field.Value);
        rows.Rows.Add(2e16, "A", 1e16);
        rows.Rows.Add(2d, "B", 1d);
        rows.Rows.Add(-2e16, "A", -1e16);
        var options = new ReportRunOptions { PrintDate = new DateTimeOffset(2026, 12, 4, 0, 0, 0, TimeSpan.Zero) };
        options.Parameters.Set("LanguageCode", 11d);
        options.Data.Add(dataset.Name, rows);
        var report = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var scalars = Assert.Single(report.Pages).Items.OfType<PlacedReportText>().Select(text => text.ScalarValue);
        Assert.Equal(new object[] { 1d, 1d }, scalars);
    }

    [Fact]
    public void CrystalRejectsCalculatedSummaryWithConflictingOrdinalAndNestedSummary() {
        var wrongSlot = Assert.Throws<ReportException>(() => Compile(CalculatedSummaryDefinition(summaryOrdinal: 8), promptLength: 16));
        Assert.Contains("Unresolved calculated summary operand", wrongSlot.Message);
        var recursive = Assert.Throws<ReportException>(() => Compile(CalculatedSummaryDefinition(input: "Total"), promptLength: 16));
        Assert.Contains("Cyclic or deep formula dependency", recursive.Message);
        var nested = Assert.Throws<ReportException>(() => Compile(CalculatedSummaryDefinition(summaryName: "@Total alias", summaryOrdinal: 10),
            promptLength: 16));
        Assert.Contains("Unresolved calculated summary operand", nested.Message);
    }

    private static byte[] CalculatedSummaryDefinition(string input = "Movement", string summaryName = "@Credit", int summaryOrdinal = 9) {
        byte[] formulaFlags = new byte[19];
        formulaFlags[2] = formulaFlags[4] = 1;
        byte[] total = Formula("Total", 0, $"Sum({{@{input}}})", [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], flags: formulaFlags);
        byte[] formulas = [
            .. total,
            .. Calculated("Movement", "{Items.Code} - {Items.Credit}", CrystalSavedFieldType.Number, false, true,
                [Reference("Items.Code", 0, 0), Reference("Items.Credit", 0, 2)]),
            .. Calculated("Credit", "If {@As of} = Date(2026,12,4) Then {Items.Credit} Else 0", CrystalSavedFieldType.Number,
                false, true, [Reference("@As of", 1, 11), Reference("Items.Credit", 0, 2)]),
            .. Calculated("Total alias", "{@Total}", CrystalSavedFieldType.Number, false, true, [Reference("@Total", 1, 7)]),
            .. Calculated("As of", "CurrentDate", CrystalSavedFieldType.Date, false, false, [], currentDate: true)
        ];
        byte[] selectionFlags = new byte[19];
        selectionFlags[2] = selectionFlags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Label} = \"Use\"",
            dependency: Reference("Items.Label", 0, 1), flags: selectionFlags);
        return [
            .. DeclarativeDefinition(extraFormulas: formulas, codeType: CrystalSavedFieldType.Number,
                extraFields: Field("Credit", CrystalSavedFieldType.Number), recordSelection: selection),
            .. Record(0x007f, Record(0x007e, Record(0x0071, [0, 0, 0, 1, 0, 6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
                new byte[4], Reference(summaryName, 1, summaryOrdinal), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(1), Word(0))
        ];
    }
}
