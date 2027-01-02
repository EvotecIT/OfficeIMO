using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Serialization;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void RdlUsesTheTypedLanguageAndCountExpressionsFromNativeLinkedData() {
        using var source = LinkedDetailReport(localize: true, delivery: true, fieldEvaluation: 1).Report;
        var native = CrystalReport.ReadLinkedDataPlan(source, []);
        var plan = CrystalReport.ReadLinkedDataExchange(ReportLinkedDataSerializer.Write(native));
        var dataset = plan.ParentDataset!;
        var child = Assert.Single(plan.Children);
        var language = Assert.Single(child.Links, link => link.ChildParameter == "Language").Formula!;
        var text = new ReportTextItem(new ReportRectangle(0, 0, 120, 12), [language], 10,
            conditions: new ReportTextConditions(child.SuppressCondition, null));
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 16), [text], dataset.Name);
        var section = new ReportSection(200, 150, 5, 5, 5, 5, 16, [band], new ReportPageBands([], [], []));
        var report = new ReportDocument(ReportDocument.CrystalPositionedProfile, [dataset], [section],
            CultureInfo.GetCultureInfo("en-US"), parameters: plan.ParentParameters);

        using var output = new MemoryStream();
        ReportResultExports.SaveRdl(report, output, OfficeLossPolicy.Report);
        var xml = XDocument.Load(output);
        XNamespace ns = xml.Root!.Name.Namespace;
        var box = Assert.Single(xml.Descendants(ns + "Textbox"));
        string value = Assert.Single(box.Descendants(ns + "Value")).Value;
        string hidden = Assert.Single(box.Descendants(ns + "Hidden")).Value;
        Assert.Contains("Fields!Lines_Locale.Value", value);
        Assert.Contains("TypeOf input Is Integer", value);
        Assert.Contains("Fields!Items_Code.Value", hidden);
        Assert.Contains("Fields!Lines_DeliveryCount.Value", hidden);
        Assert.Contains("Double.IsNaN", hidden);
        Assert.Contains("Double.IsInfinity", hidden);
    }

    [Fact]
    public void DataOnlyDetailKeepsTheChildAndChecksTheVisibilityFormulaSlotWithoutExecutingIt() {
        using var source = LinkedDetailReport(localize: true, filter: "UnknownFunction({Items.Code})").Report;
        var definition = CrystalReport.ReadDefinition(source);

        Assert.True(definition.IsComplete);
        var section = Assert.Single(definition.Sections);
        Assert.Equal((CrystalSectionKind.Detail, "DetailSerials", 400), (section.Kind, section.Name, section.HeightTwips));
        Assert.True(section.Suppressed);
        Assert.True(section.KeepTogether);
        Assert.Equal(("Visibility", "@Section_Visibility"), Assert.Single(section.Conditions));
        var child = Assert.Single(definition.Subreports);
        Assert.Equal(Assert.Single(section.Objects).Name, child.ObjectName);
        Assert.Equal(new[] { ("Lines.LineNum", "Line"), ("@LineLanguage", "Language") }, child.Links);
        Assert.True(child.Definition?.IsComplete);
        source.Position = 0;
        Assert.Throws<ReportException>(() => CrystalReport.ReadLinkedDataPlan(source, []));

        using var mismatched = LinkedDetailReport(localize: true, visibilityOrdinal: 8).Report;
        var partial = CrystalReport.ReadDefinition(mismatched);
        Assert.False(partial.IsComplete);
        Assert.Contains(partial.Findings, finding => finding.Code == "CRYSTAL_DEFINITION_PARTIAL"
            && finding.Location?.StartsWith("Contents@", StringComparison.Ordinal) == true);
        Assert.Equal(child.Links, Assert.Single(partial.Subreports).Links);
    }

    [Fact]
    public void NativeDetailLinkBindsAnOtherwiseUnreferencedParentField() {
        var (report, decodedBytes) = LinkedDetailReport();
        using var source = report;
        var limits = new LegacyImportLimits { MaxResourceBytes = decodedBytes };

        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 240, limits);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Lines.LineNum", typeof(int));
        rows.Rows.Add(42, "First row", 18);
        rows.Rows.Add(43, "Second row", 25);
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9);

        var data = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();

        Assert.Equal(new[] { 18, 25 }, Assert.Single(data.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<int>(row["Lines.LineNum"])));
        var print = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", print.Code);
        Assert.Contains("Expected Crystal record 009b", print.Message);
    }

    [Theory]
    [InlineData("Formula", 2, "consistent qualified reference")]
    [InlineData("Embedded text", 2, "consistent qualified reference")]
    [InlineData(null, 3, "Unresolved subreport link")]
    public void RootBindingRejectsAConflictingQualifierOrAnInvalidLinkOrdinal(string? conflict, int ordinal, string diagnostic) {
        var (report, _) = LinkedDetailReport(conflict, ordinal);
        using var source = report;

        var error = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(source, [], useSavedData: false, 240));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(diagnostic, error.Message);
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(false, 1)]
    [InlineData(true, 0)]
    [InlineData(true, 1)]
    [InlineData(true, 1, true)]
    public void LinkedDetailResolvesOnlyVisibleRowsUsingTheNativeCountAndLanguageFormulas(bool delivery, byte fieldEvaluation,
        bool compound = false) {
        using var source = LinkedDetailReport(localize: true, delivery: delivery, fieldEvaluation: fieldEvaluation,
            filter: compound ? "{Items.Code} + {Lines.DeliveryCount} = 0" : null,
            language: compound ? "If {Lines.Locale} = 9 Then 'DE' Else 'EN'" : null).Report;
        var native = CrystalReport.ReadLinkedDataPlan(source, []);
        var plan = CrystalReport.ReadLinkedDataExchange(ReportLinkedDataSerializer.Write(native));
        source.Position = 0;
        Assert.Null(CrystalReport.InspectReport(source, [], 240).DataDiagnostic);
        using var parent = new DataTable();
        Type countType = fieldEvaluation == 1 ? typeof(double) : typeof(int);
        Assert.Equal(countType, plan.ParentDataset?.FieldTypes?["Items.Code"]);
        parent.Columns.Add("Items.Code", countType);
        parent.Columns.Add("Lines.LineNum", typeof(int));
        parent.Columns.Add("Lines.Locale", typeof(int));
        if (delivery) parent.Columns.Add("Lines.DeliveryCount", countType);
        object occurringCount = fieldEvaluation == 1 ? (object)0.375d : 1;
        parent.Rows.Add(delivery ? [occurringCount, 21, 3, 0] : [occurringCount, 21, 3]);
        parent.Rows.Add(delivery ? [0, 22, 3, 0] : [0, 22, 3]);
        parent.Rows.Add(delivery ? [0, 23, 9, 2] : [2, 23, 9]);
        var options = new ReportData { Tables = { ["Records"] = parent } };
        options.Parameters.Set("LanguageCode", 9);
        using var child = new DataTable();
        child.Columns.Add("Quantity", typeof(int));
        child.Rows.Add(42);
        var requests = new List<(int? Row, double Line, string Language)>();
        DataTable Resolve(ReportSubreportRequest request, CancellationToken token) {
            requests.Add((request.DetailRowIndex, (double)request.Parameters["Line"], (string)request.Parameters["Language"]));
            return child;
        }

        var result = plan.ResolveDetailRows(options, Resolve, default);
        try {
            Assert.Equal(new[] { ((int?)0, 21d, "EN"), ((int?)2, 23d, "DE") }, requests);
            Assert.All(result, item => Assert.Equal(42, Assert.Single(item.Rows.Rows.Cast<DataRow>())["Quantity"]));
        } finally {
            foreach (var item in result) item.Dispose();
        }

        if (delivery) {
            requests.Clear();
            parent.Rows[2]["Lines.DeliveryCount"] = fieldEvaluation == 1 ? (object)double.NaN : DBNull.Value;
            var error = Assert.Throws<ReportException>(() => plan.ResolveDetailRows(options, Resolve, default));
            Assert.Equal("CRYSTAL_SUBREPORT_LINK_VALUE", error.Code);
            Assert.Empty(requests);
        }
    }

    [Theory]
    [InlineData(0, true, "Unused linked formula dependency")]
    [InlineData(2, false, "Linked formula attributes")]
    public void NativeDetailRejectsUnqualifiedMetadataInTheDeliveryCondition(byte fieldEvaluation, bool unusedDependency, string diagnostic) {
        using var source = LinkedDetailReport(delivery: true, fieldEvaluation: fieldEvaluation, unusedDependency: unusedDependency).Report;
        var failure = Assert.Throws<ReportException>(() => CrystalReport.ReadLinkedDataPlan(source, []));

        Assert.Equal("CRYSTAL_SUBREPORT_UNSUPPORTED", failure.Code);
        Assert.Contains(diagnostic, failure.Message);
    }

    [Fact]
    public void EmptyFlaggedSelectionRetainsTheRowsOnlyInTheLinkedDetailChild() {
        var flagged = Formula("Record Selection", 1, flags: [0, 0, 1, .. new byte[7], 1, .. new byte[5], 1, 0, 0]);
        using var source = LinkedDetailReport(childSelection: flagged).Report;
        var child = CrystalReport.LoadLinkedChildReport(source, [], 1, 240);
        using var rows = new DataTable();
        rows.Columns.Add("Code", typeof(int));
        rows.Columns.Add("Label", typeof(string));
        rows.Rows.Add(42, "First row");
        rows.Rows.Add(77, "Second row");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9);

        var result = child.Compile(ReportOutputs.ExcelData).Prepare(options).Run();

        Assert.Equal(new[] { 42, 77 }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<int>(row["Items.Code"])));
        var root = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(recordSelection: flagged), promptLength: 16));
        Assert.Contains("Formula attributes", root.Message);

        var active = Formula("Record Selection", 1, "{Items.Code}>=42", dependency: Reference("Items.Code", 0, 0),
            flags: [0, 0, 1, .. new byte[7], 1, .. new byte[5], 1, 0, 0]);
        using var activeSource = LinkedDetailReport(childSelection: active).Report;
        var error = Assert.Throws<ReportException>(() => CrystalReport.LoadLinkedChildReport(activeSource, [], 1, 240));
        Assert.Contains("Formula attributes", error.Message);
    }

    private static (MemoryStream Report, int DefinitionBytes) LinkedDetailReport(string? conflict = null, int ordinal = 2,
        bool localize = false, bool delivery = false, byte fieldEvaluation = 0, bool unusedDependency = false,
        byte[]? childSelection = null, string? filter = null, string? language = null,
        string linkTable = "Lines", string linkField = "LineNum", int visibilityOrdinal = 7) {
        string suppression = filter ?? (delivery && !unusedDependency ? "{Items.Code}=0 AND {Lines.DeliveryCount}=0" : "{Items.Code}=0");
        byte[] visibility = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Section_Visibility"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(delivery ? 2 : 1), Reference("Items.Code", 0, 0), delivery ? Reference("Lines.DeliveryCount", 0, 3) : [],
            FormulaSource(suppression), [6, 22, 0, 1, .. new byte[13], fieldEvaluation, 0, 0]), new byte[4]);
        int languageField = delivery ? 4 : 3;
        var countType = fieldEvaluation == 1 ? CrystalSavedFieldType.Number : CrystalSavedFieldType.Int32;
        byte[] formulas = [.. visibility,
            .. (localize ? Calculated("LineLanguage", language ?? "Switch({Lines.Locale}=9,'DE',True,'EN')", CrystalSavedFieldType.String,
                false, true, [Reference("Lines.Locale", 0, languageField)], textBytes: 6, fieldEvaluation: fieldEvaluation == 1) : []),
            .. (conflict == "Formula" ? Calculated("Line", "{Different.LineNum}", CrystalSavedFieldType.Number, false, true,
                [Reference("Different.LineNum", 0, 2)]) : [])];
        byte[] root = [.. DeclarativeDefinition(codeType: countType, extraFormulas: formulas,
            extraFields: [.. Field(linkField, CrystalSavedFieldType.Int32),
                .. (delivery ? Field("DeliveryCount", countType) : []),
                .. (localize ? Field("Locale", CrystalSavedFieldType.Int32) : [])]),
            .. (conflict == "Embedded text" ? Record(0x00c4, Reference("Different.LineNum", 0, 2), new byte[10], Word(2), [0]) : []),
            .. Record(0x0086),
            .. LinkedDetailAreaFormat(),
            .. Record(0x0095, Record(0x008c, Dword(400), Word(0), Word(1), Name("DetailSerials"))),
            .. LinkedDetailSectionFormat(visibilityOrdinal),
            .. LinkedObject("Serials", 1, childSelection is null ? 21 : 0, Reference(linkTable + "." + linkField, 0, ordinal), detail: true,
                extraLink: localize ? Record(0x0106, Word(22), Reference("@LineLanguage", 1, 8), Word(1)) : null),
            .. Record(0x0096), .. Record(0x0087)];
        byte[] child = [.. Record(0x0064, Word(12), new byte[5], Name("Serial detail")),
            .. (childSelection is null ? [.. Field("Quantity", CrystalSavedFieldType.Int32), .. LanguageParameter("Line", 21, command: localize)]
                : DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, recordSelection: childSelection)),
            .. (localize ? TextParameter("Language", 22, command: false, choices: []) : [])];
        return (new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(root)),
            new OfficeCompoundStream("PromptManager", new byte[16]),
            new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child)),
            .. (childSelection is null ? [] : new[] { new OfficeCompoundStream("Subdocument 1/PromptManager", new byte[16]) })
        ])), root.Length + child.Length);
    }

    private static byte[] LinkedDetailAreaFormat() =>
        Record(0x00ff, Record(0x00fe, [4, 0, 1, 0, 0, 0, 1, 0, 1, .. new byte[14], 255, 255, 255, 255,
            0, 1, .. new byte[9], 1, .. new byte[14]]), FooterUnsetReferences(14));

    private static byte[] LinkedDetailSectionFormat(int visibilityOrdinal = 7) =>
        Record(0x00ff, Record(0x00fe, [4, 0, 1, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, .. new byte[8],
            255, 255, 255, 255, 0, 1, .. new byte[9], 1, .. new byte[14]]),
            Reference("@Section_Visibility", 1, visibilityOrdinal), FooterUnsetReferences(13));
}
