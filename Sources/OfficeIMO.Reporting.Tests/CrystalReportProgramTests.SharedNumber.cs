using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void SharedNumberAddsOnlySelectedChildRowsOnceAcrossPagesAndPreparations() {
        using var source = SharedNumberReport();
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 240);
        var plan = definition.Compile(ReportOutputs.ExcelData | ReportOutputs.Pdf);
        using var parent = definition.CreateDataTable("Records");
        parent.Rows.Add(1, "First", "A");
        parent.Rows.Add(11, "Omitted", "B");
        parent.Rows.Add(2, "Empty", "C");
        parent.Rows.Add(1, "Repeat", "D");
        var requests = new List<int>();
        using var children = new DataTable();
        children.Columns.Add("Amount", typeof(double));
        children.Columns.Add("Parent", typeof(int));
        children.Rows.Add(10.25d, 1);
        children.Rows.Add(900d, 999);
        children.Rows.Add(-2d, 1);
        var options = new ReportData {
            SubreportResolver = (request, _) => {
                requests.Add(Assert.IsType<int>(request.DetailRowIndex));
                Assert.Equal(request.DetailRowIndex == 1 ? 2d : 1d, Assert.Single(request.Parameters).Value);
                return children;
            }
        };
        options.Tables["Records"] = parent;
        var prepared = plan.Prepare(options);
        Assert.Equal(new[] { 0, 1, 2 }, requests);
        children.Clear();
        foreach (var run in new[] { prepared.Run(), prepared.Run() }) {
            Assert.True(run.Pages.Count >= 2);
            Assert.Equal(new[] { "First", "Empty", "Repeat" }, Assert.Single(run.Tables).Rows.Cast<DataRow>().Select(row => row["Items.Label"]));
            Assert.Equal(new[] { "10.25", "8.25", "18.50", "16.50", "16.50" },
                run.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).Select(text => text.Value).Where(value => value.Contains('.')));
            using var output = new MemoryStream();
            run.SaveAsPdf(output);
            using var pdf = OfficeIMO.Pdf.PdfDocument.Load(output.ToArray());
            Assert.Contains("16.50", pdf.ExtractText());
        }
        Assert.Equal(3, requests.Count);
        Assert.Contains("0.00", plan.Prepare(options).Run().Pages.Last().Items.OfType<PlacedReportText>().Select(text => text.Value));
        children.Rows.Add(DBNull.Value, 1);
        Assert.Equal("REPORT_SUBREPORT_TOTAL", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
        children.Clear();
        children.Rows.Add(double.MaxValue, 1);
        children.Rows.Add(double.MaxValue, 1);
        Assert.Equal("REPORT_SUBREPORT_TOTAL", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
        options.MaxWork = 1;
        Assert.Equal("REPORT_WORK_LIMIT", Assert.Throws<OfficeLimitExceededException>(() => plan.Prepare(options)).Code);
    }

    [Theory]
    [InlineData("Operation", "-10.25", "-8.25", "-8.25")]
    [InlineData("Display", "-10.25", "-8.25", "8.25")]
    [InlineData("Basic", "30.75", "24.75", "24.75")]
    [InlineData("Seed", "25.25", "23.25", "23.25")]
    [InlineData("Absolute", "10.25", "12.25", "12.25")]
    [InlineData("Final", "10.25", "8.25", "16.50")]
    public void LinkedFormulaStateAndDisplayedValuesArePreparedIndependently(string variant, string first, string last, string footer) {
        using var source = SharedNumberReport(variant);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 240);
        using var parent = definition.CreateDataTable("Records");
        parent.Rows.Add(1, "Order", "A");
        using var children = new DataTable();
        children.Columns.Add("Amount", typeof(double));
        children.Columns.Add("Parent", typeof(int));
        children.Rows.Add(10.25d, 1);
        children.Rows.Add(-2d, 1);
        var data = new ReportData { SubreportResolver = (_, _) => children };
        data.Tables["Records"] = parent;
        var prepared = definition.Compile(ReportOutputs.Pdf).Prepare(data);
        children.Clear();
        foreach (var run in new[] { prepared.Run(), prepared.Run() }) {
            var amounts = run.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>())
                .Select(text => text.Value).Where(value => value.Contains('.'));
            Assert.Equal(new[] { first, last, footer }, amounts);
        }
    }

    [Theory]
    [InlineData("Alias")]
    [InlineData("Hidden")]
    [InlineData("OnDemandTarget")]
    [InlineData("Variable")]
    [InlineData("Selection")]
    [InlineData("Link")]
    [InlineData("Scope")]
    [InlineData("Reset")]
    [InlineData("Other")]
    [InlineData("Overwrite")]
    public void SharedNumberRejectsConflictingStatementsAndLinks(string change) {
        using var source = SharedNumberReport(change);
        var failure = Assert.Throws<ReportException>(() =>
            CrystalReport.LoadReport(source, [], useSavedData: false, 240).Definition.Compile(ReportOutputs.Pdf));
        Assert.Equal(change is "Scope" or "Link" or "Alias" or "OnDemandTarget" or "Overwrite" ? "CRYSTAL_DATA_UNSUPPORTED" : "CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
    }

    [Fact]
    public void LinkedParentFieldMustMatchTheQualifiedCatalogColumnAtItsOrdinal() {
        var (root, child) = SharedNumberDefinitions("Qualifier");
        var limits = new LegacyImportLimits();
        CrystalSubreportReader.ReadRootData(root, _ => child, limits, default, out var invocations);
        var failure = Assert.Throws<ReportException>(() => CrystalReportProgram.Read(root, [
            new CrystalDatabaseField("Items.Id", CrystalSavedFieldType.Int32),
            new CrystalDatabaseField("Items.Label", CrystalSavedFieldType.String),
            new CrystalDatabaseField("Items.Note", CrystalSavedFieldType.String),
            new CrystalDatabaseField("Other.Id", CrystalSavedFieldType.Int32)
        ], null, limits, default, loadRootInvocations: () => invocations));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
    }

    [Fact]
    public void OnDemandDetailLinkFiltersTheParentWithoutRunningTheChild() {
        using var source = SharedNumberReport("OnDemand");
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 240);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(11, "Omit", "A");
        rows.Rows.Add(10, "Keep", "B");
        var options = new ReportData {
            SubreportResolver = (_, _) => throw new InvalidOperationException("The child is on demand.")
        };
        options.Tables["Records"] = rows;
        var result = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
        using var data = result.CopyData("Records");
        Assert.Equal("Keep", Assert.Single(data.Rows.Cast<DataRow>())["Items.Label"]);
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("on-demand subreport", error.Message);
        source.Position = 0;
        Assert.Throws<ReportException>(() => CrystalReport.ReadLinkedDataPlan(source, []));
    }

    private static MemoryStream SharedNumberReport(string? change = null) {
        var (root, child) = SharedNumberDefinitions(change);
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(root)),
            new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child)),
            new OfficeCompoundStream("Subdocument 1/PromptManager", new byte[16])
        ]));
    }

    private static (byte[] Root, byte[] Child) SharedNumberDefinitions(string? change) {
        bool staticLink = change is "StaticDetail" or "MismatchedDetail" or "DirectDetail" or "DirectMismatch";
        bool withoutReset = staticLink || change is "OnDemand" or "OnDemandTarget";
        const string prefix = "WhilePrintingRecords; Shared NumberVar ";
        string variable = change == "Variable" ? "Other" : "Balance";
        byte[] reset = Shared("Reset", prefix + (change == "Seed" ? "Balance := 15; ''" : "Balance := 0; ''"), reset: true);
        byte[] total = Shared("Result", prefix + (change switch {
            "Final" => "Balance; Balance * 2",
            "Overwrite" => "Balance; Balance := 1",
            _ => "Balance; Balance"
        }));
        string update = change switch {
            "Operation" => $"{variable} := {variable} - {{Lines.Amount}}; {variable}",
            "Scaled" => $"{variable} := {variable} + {{Lines.Amount}} * 2; {variable}",
            "Absolute" => $"Local NumberVar x := Abs({{Lines.Amount}}); {variable} := {variable} + x; {variable}",
            "Display" => $"{variable} := {variable} + {{Lines.Amount}}; -{variable}",
            "Other" => $"{variable} := {variable} + {{Lines.Other}}; {variable}",
            _ => $"{variable} := {variable} + {{Lines.Amount}}; {variable}"
        };
        string childFormula = change == "Basic"
            ? "WhilePrintingRecords\nShared Balance As Number\nBalance = Balance + {Lines.Amount} * 3\nFormula = Balance"
            : prefix + $"{variable}; " + update;
        byte[] add = Shared("Running", childFormula, basic: change == "Basic",
            dependency: Reference("Lines.Amount", 0, 0));
        byte[] link = LinkedObject("Orders", 1, 0, Reference(change == "Qualifier" ? "Other.Id" : "Items.Id", 0, 0), true, placement: (5500, 0),
            left: 2700, selectionField: change is "Link" or "OnDemandTarget" ? 0 : 1,
            onDemand: withoutReset && change is not ("DirectDetail" or "DirectMismatch"));
        byte[] root = [
            .. Record(0x0064, Word(14), new byte[5]), .. Record(0x016d, new byte[32]),
            .. Field("Id", CrystalSavedFieldType.Int32), .. Field("Label", CrystalSavedFieldType.String),
            .. Field("Note", CrystalSavedFieldType.String),
            .. (change == "Qualifier" ? Field("Id", CrystalSavedFieldType.Int32) : []), .. (withoutReset ? [] : reset), .. (withoutReset ? [] : total),
            .. (change == "Alias" ? Calculated("Early", "{@Result}", CrystalSavedFieldType.Number, false, true,
                [Reference("@Result", 1, 1)]) : []),
            .. Formula("Record Selection", 1, "{Items.Id} <= 10", dependency: Reference("Items.Id", 0, 0), flags: [0, 0, 1, .. new byte[16]]),
            .. (withoutReset ? Calculated("NoteValue", "{Items.Note}", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Note", 0, 2)]) : []),
            .. Settings("Balance"),
            .. (withoutReset ? RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false,
                linkedDetail: (LinkedDetailAreaFormat(), SelectedDetailPlacement([], [], link)))
                : RecordScopedPageLayout(headerName: "@Reset", headerIndex: 0, includeReportHeader: change != "Reset",
                includePageHeader: false, footerName: "@Result", footerIndex: 1, pageHeight: 2200, selectedChild: link))];
        byte[] parameter = Record(0x007a, Record(0x0071, Name("ParentId"), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            Word(0), Name("Parent ID"), Word(1), Reference(string.Empty, 0, 0xffff), [6], Word(0), Word(0),
            [71, 239, 255, 255, 224, 0, 0, 0, 199, 239, 255, 255, 224, 0, 0, 0], [0, 0, 0, 1, 0],
            Enumerable.Repeat(byte.MaxValue, 32).ToArray(), [0, 0, 1, 0, 0, 0, 0, 0, 1, .. new byte[7], 1],
            Name("ParentId"), new byte[8], [0], Name(string.Empty), Name("crobj://{11111111-2222-3333-4444-555555555555}"), new byte[4]);
        parameter[3] = 1;
        byte[] child = [
            .. Record(0x0064, Word(14), new byte[5], Name("Orders")),
            .. Record(0x016d, Dword(0), Dword(8), Dword(8), Dword(8), new byte[8], Dword(16), Dword(0)),
            .. Field("Amount", CrystalSavedFieldType.Number), .. Field("Parent", CrystalSavedFieldType.Int32),
            .. parameter, .. staticLink ? Calculated("Running", "ToText({Lines.Amount}, 2)", CrystalSavedFieldType.String,
                false, true, [Reference("Lines.Amount", 0, 0)]) : add, .. Record(0x0077, Record(0x0076,
                Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
                Word(2), Reference("Lines.Parent", 0, 1), Reference("?ParentId", 5, 0),
                FormulaSource(change is "Selection" or "MismatchedDetail" or "DirectMismatch" ? "{Lines.Parent} >= {?ParentId}" : "{Lines.Parent} = {?ParentId}"),
                [1, 0, 0, 1, .. new byte[16]]), new byte[4]),
            .. Settings(variable),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                suppressedReportFooter: change == "Hidden" ? InlineCalculatedTextObject(InlineCalculatedRun("@Running", 0, 0)) : null,
                displayedDetail: ("@Running", 0, !staticLink, null))];
        return (root, child);

        byte[] Settings(string symbol) => [
            .. Formula("Group Selection", 2),
            .. Record(0x0160, [0, 1, 2, .. new byte[6], 0, 2, .. new byte[5], 1, .. new byte[7], 1, 0, 1, .. new byte[9], 1, 0, 1, .. new byte[6]]),
            .. Formula("Saved Data Selection", 23),
            .. (withoutReset ? [] : Record(0x0116, Word(1))),
            .. (withoutReset ? [] : Record(0x0118, Name(symbol), [1, change == "Scope" ? (byte)1 : (byte)0])),
            .. (withoutReset ? [] : Record(0x0117))];

        static byte[] Shared(string name, string expression, bool reset = false, byte[]? dependency = null, bool basic = false) {
            byte[] data = Formula(name, 0, expression, reset ? [11, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2] : [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8],
                dependency, [0, 0, dependency is null ? (byte)0 : (byte)1, 0, 0, 0, 1, .. new byte[5],
                    reset || dependency is not null ? (byte)1 : (byte)0, 0, 0, basic ? (byte)1 : (byte)0, 0, 0, 0]);
            if (reset || dependency is not null) data[data.Length - 1] = 1;
            return data;
        }
    }

    private static byte[] SelectedDetailSection(byte[] first, byte[] second, byte[] child) => [
        .. Record(0x008a, Dword(0), Word(1)), .. Record(0x009c), .. LinkedDetailAreaFormat(),
        .. SelectedDetailPlacement(first, second, child), .. Record(0x008b)];

    private static byte[] SelectedDetailPlacement(byte[] first, byte[] second, byte[] child) => [
        .. Record(0x0095, Record(0x008c, Dword(760), Word(0), Word(first.Length == 0 ? 1 : 3), Name("Detail"))),
        .. Record(0x009d), .. Record(0x00ff, Record(0x00fe, [4, 0, 1, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 1, .. new byte[8],
            255, 255, 255, 255, 0, 1, .. new byte[9], 1, .. new byte[14]]), FooterUnsetReferences(14)),
        .. first, .. second, .. child, .. Record(0x0096)];
}
