using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void PageOrientationFollowsTheSheetInStandaloneAndCombinedFlowOutputs() {
        var formula = Calculated("Orientation", "If CurrentPageOrientation = crLandscape Then 'Wide' Else 'Tall'",
            CrystalSavedFieldType.String, false, false, [], printPhase: true);
        using var input = BlankSectionReport([.. DeclarativeDefinition(extraFormulas: formula),
            .. RecordScopedPageLayout(includeReportHeader: false, includePageHeader: false, includeReportFooter: false,
                displayedDetail: ("@Orientation", 7, false, null), pageHeight: 4500)]);
        var report = CrystalReport.LoadReport(input, [], useSavedData: false, 200).Definition;
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add((short)1, "A");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var bound = report.WithData(options);
        foreach (var output in new[] { ReportOutputs.Word, ReportOutputs.HtmlResponsive | ReportOutputs.Pdf, ReportOutputs.Rtf }) {
            var result = bound.Evaluate(output, null, default);
            var text = result.FlowSections.SelectMany(section => section.Body).SelectMany(band => band.Items.OfType<PlacedReportText>());
            Assert.Equal("Wide", Assert.Single(text).Value);
            if ((output & ReportOutputs.Pdf) != 0)
                Assert.Equal("Wide", Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>()).Value);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeBasicCalculatedFieldKeepsItsBranchesThroughPrintAndRdl(bool selectCase) {
        string formula = selectCase
            ? """
              Select Case {Items.Code}
                  Case 0 To 4, 9
                      Formula = "Small"
                  Case Is < 0
                      Formula = "Below"
                  Case Else
                      Formula = "Other"
              End Select
              """
            : """
              Rem Classify the row
              If {Items.Code} >= 0 And {Items.Code} <= 4 Or _
                 {Items.Code} = 9 Then
                  Let Formula = "Small" ' inclusive range
              ElseIf {Items.Code} < 0 Then
                  Formula = "Below"
              Else
                  Formula = "Other"
              End If
              """;
        using var native = BasicCalculatedFieldReport(formula);
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        foreach (short code in new short[] { 0, 4, 9, -1, 5 }) rows.Rows.Add(code, "Source");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();
        Assert.Equal(new[] { "Small!", "Small!", "Small!", "Below!", "Other!" },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(item => item.Value));
        Assert.Equal(new short[] { 0, 4, 9, -1, 5 },
            Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<short>(row["Items.Code"])));

        using var destination = new MemoryStream();
        ReportResultExports.SaveRdl(definition, destination, OfficeLossPolicy.Report);
        destination.Position = 0;
        var rdl = XDocument.Load(destination);
        XNamespace ns = rdl.Root!.Name.Namespace;
        Assert.Contains(rdl.Descendants(ns + "Value"), value => value.Value.Contains("Fields!Items_Code.Value")
            && value.Value.Contains("\"Below\"") && value.Value.Contains("\"Small\"") && value.Value.Contains("\"Other\""));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void BasicLocalsReturnTheirSelectedBranchForEveryRowAndExportEditableExpressions(bool numeric) {
        const string caption = """
            Dim label As String
            If {Items.Code} < 0 Then
                label = "Below"
            Else
                If {Items.Code} = 0 Then
                    label = "Zero"
                Else
                    label = "Above"
                End If
            End If
            Formula = Label
            """;
        const string amount = """
            Dim total As Double
            Select Case CDbl({Items.Code})
                Case Is >= 5
                    total = CDbl({Items.Code}) * 2
                Case Else
                    total = CDbl({Items.Code})
            End Select
            Let Formula = total
            """;
        byte[] reference = Reference("Items.Code", 0, 0);
        byte[] formulas = [
            .. Calculated("Label", caption, CrystalSavedFieldType.String, false, true, [reference], basicSyntax: true),
            .. Calculated("Amount", amount, CrystalSavedFieldType.Number, false, true, [reference], basicSyntax: true)
        ];
        using var native = BlankSectionReport([.. DeclarativeDefinition(extraFormulas: formulas),
            .. RecordScopedPageLayout(includeReportHeader: false, includePageHeader: false, includeReportFooter: false,
                displayedDetail: numeric ? ("@Amount", 8, true, null) : ("@Label", 7, false, null), pageHeight: 4500)]);
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = definition.CreateDataTable("Records");
        foreach (short code in new short[] { 5, -1, 0, 4 }) rows.Rows.Add(code, "Source");
        var options = new ReportData { Culture = System.Globalization.CultureInfo.InvariantCulture };
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var items = result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>();
        if (numeric) Assert.Equal(new[] { 10d, -1d, 0d, 4d }, items.Select(item => Assert.IsType<double>(item.ScalarValue)));
        else Assert.Equal(new[] { "Above", "Below", "Zero", "Above" }, items.Select(text => text.Value));
        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        rdl.Position = 0;
        var document = XDocument.Load(rdl);
        Assert.Contains(document.Descendants(document.Root!.Name.Namespace + "Value"), value =>
            value.Value.Contains("Fields!Items_Code.Value") && (numeric ? value.Value.Contains("*")
                : value.Value.Contains("Above") && value.Value.Contains("Below")));
    }

    [Theory]
    [InlineData("Dim x As String : x = {Items.Code} : Formula = x", true)]
    [InlineData("Dim x As String : x = ToText({Items.Code}) : Formula = y", true)]
    [InlineData("Dim x As Double : x = ToText({Items.Code}) : Formula = x", true)]
    [InlineData("Dim Formula As String : Formula = ToText({Items.Code}) : Formula = Formula", true)]
    [InlineData("Formula = {Items.Code}", false)]
    [InlineData("If {Items.Code} < 1 Then Formula = \"A\" Else Formula = 1", true)]
    [InlineData("Formula = \"Visible\" : Undeclared = {Items.Code}", true)]
    public void NativeBasicFormulaRequiresTheStoredDialectAndAQualifiedResult(string source, bool basicSyntax) {
        using var native = BasicCalculatedFieldReport(source, basicSyntax);
        var failure = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.StartsWith("Basic caption", failure.Location, StringComparison.Ordinal);
    }

    [Fact]
    public void BasicLocalDefaultsAreIndependentOfThePreviousFormulaAssignment() {
        using var native = BasicCalculatedFieldReport("Dim x As String : If {Items.Code} = 1 Then x = \"A\" Else Formula = \"B\" : Formula = x");
        var report = CrystalReport.Load(native);
        using var table = report.CreateDataTable("Records");
        table.Rows.Add((short)1, "First");
        table.Rows.Add((short)2, "Second");
        var data = new ReportData { Tables = { ["Records"] = table } };
        data.Parameters.Set("LanguageCode", 11d);
        var page = Assert.Single(report.WithData(data).Evaluate(ReportOutputs.Pdf, null, default).Pages);
        Assert.Equal(new[] { "A!", "!" }, page.Items.OfType<PlacedReportText>().Select(item => item.Value));
    }

    [Fact]
    public void NativeBasicSelectCaseEvaluatesItsSelectorOnceAcrossAlternatives() {
        string alternatives = string.Join(", ", Enumerable.Range(1, 34).Select(index => $"\"Code{index:D2}\""));
        string formula = $$"""
            Select Case {Items.Label} & ""
                Case {{alternatives}}
                    Formula = "Matched"
                Case Else
                    Formula = "Fallback"
            End Select
            """;
        using var native = BasicCalculatedFieldReport(formula, textSelector: true);
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, new string('A', 65_000));
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal("Fallback!", Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>()).Value);
    }

    [Fact]
    public void NativeBasicBooleanBranchesCanDriveAPrintedFormulaAndEditableRdl() {
        using var native = BasicCalculatedFieldReport("If {Items.Code} >= 0 Then Formula = True Else Formula = False", booleanResult: true);
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)0, "zero");
        rows.Rows.Add((short)-1, "negative");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new[] { "Accept", "Review" }, Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(item => item.Value));
        using var destination = new MemoryStream();
        ReportResultExports.SaveRdl(definition, destination, OfficeLossPolicy.Report);
        destination.Position = 0;
        var rdl = XDocument.Load(destination);
        XNamespace ns = rdl.Root!.Name.Namespace;
        Assert.Contains(rdl.Descendants(ns + "Value"), value => value.Value.Contains("Fields!Items_Code.Value")
            && value.Value.Contains("\"Accept\"") && value.Value.Contains("\"Review\""));
    }

    [Fact]
    public void NativeBasicBooleanBranchesCanDrivePageHeaderVisibilityInRdl() {
        using var native = BasicCalculatedFieldReport("If {Items.Code} >= 0 Then Formula = True Else Formula = False",
            booleanResult: true, conditionalHeader: true);
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)0, "source");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        Assert.Equal("Accept", Assert.Single(Assert.Single(plan.Prepare(options).Run().Pages).Items.OfType<PlacedReportText>()).Value);
        rows.Rows[0]["Items.Code"] = (short)-1;
        Assert.Equal(new[] { "Conditional heading", "Review" },
            Assert.Single(plan.Prepare(options).Run().Pages).Items.OfType<PlacedReportText>().Select(item => item.Value));

        using var destination = new MemoryStream();
        ReportResultExports.SaveRdl(definition, destination, OfficeLossPolicy.Report);
        destination.Position = 0;
        var rdl = XDocument.Load(destination);
        XNamespace ns = rdl.Root!.Name.Namespace;
        var header = Assert.Single(rdl.Descendants(ns + "PageHeader"));
        Assert.Contains(header.Descendants(ns + "Hidden"), value => value.Value.Contains("CBool") && value.Value.Contains("ReportItems!"));
    }

    private static MemoryStream BasicCalculatedFieldReport(string source, bool basicSyntax = true, bool textSelector = false,
        bool booleanResult = false, bool conditionalHeader = false) {
        byte[] reference = textSelector ? Reference("Items.Label", 0, 1) : Reference("Items.Code", 0, 0);
        byte[] formulas = [
            .. Calculated("Basic caption", source, booleanResult ? CrystalSavedFieldType.Boolean : CrystalSavedFieldType.String,
                false, true, [reference], basicSyntax: basicSyntax),
            .. Calculated("Displayed caption", booleanResult ? "If {@Basic caption} Then 'Accept' Else 'Review'" : "{@Basic caption} & '!'",
                CrystalSavedFieldType.String, true, false, [Reference("@Basic caption", 1, 7)]),
            .. (conditionalHeader ? PrintCondition("Section_Visibility", 22, "{@Basic caption}",
                [Reference("@Basic caption", 1, 7)], 1) : [])
        ];
        return BlankSectionReport([.. DeclarativeDefinition(extraFormulas: formulas),
            .. RecordScopedPageLayout(includeReportHeader: false, includePageHeader: conditionalHeader, includeReportFooter: false,
                pageHeaderVisibility: conditionalHeader ? 9 : null,
                pageHeaderObject: conditionalHeader ? InlineCalculatedTextObject(InlineLiteralRun("Conditional heading")) : null,
                displayedDetail: ("@Displayed caption", 8, false, null), pageHeight: 4500)]);
    }
}
