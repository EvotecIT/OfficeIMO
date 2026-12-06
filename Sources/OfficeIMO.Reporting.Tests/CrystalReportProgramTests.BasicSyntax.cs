using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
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
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        foreach (short code in new short[] { 0, 4, 9, -1, 5 }) rows.Rows.Add(code, "Source");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(new[] { "Small!", "Small!", "Small!", "Below!", "Other!" },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(item => item.Value));
        Assert.Equal(new short[] { 0, 4, 9, -1, 5 },
            Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<short>(row["Items.Code"])));

        using var destination = new MemoryStream();
        RdlReport.Save(definition, destination, OfficeConversionLossPolicy.Allow);
        destination.Position = 0;
        var rdl = XDocument.Load(destination);
        XNamespace ns = rdl.Root!.Name.Namespace;
        Assert.Contains(rdl.Descendants(ns + "Value"), value => value.Value.Contains("Fields!Items_Code.Value")
            && value.Value.Contains("\"Below\"") && value.Value.Contains("\"Small\"") && value.Value.Contains("\"Other\""));
    }

    [Theory]
    [InlineData("Formula = {Items.Code}", false)]
    [InlineData("If {Items.Code} < 1 Then Formula = \"A\" Else Formula = 1", true)]
    [InlineData("Formula = \"Visible\" : Undeclared = {Items.Code}", true)]
    public void NativeBasicFormulaRequiresTheStoredDialectAndAQualifiedResult(string source, bool basicSyntax) {
        using var native = BasicCalculatedFieldReport(source, basicSyntax);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.StartsWith("Basic caption", failure.Location, StringComparison.Ordinal);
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
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, new string('A', 65_000));
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal("Fallback!", Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>()).Value);
    }

    [Fact]
    public void NativeBasicBooleanBranchesCanDriveAPrintedFormulaAndEditableRdl() {
        using var native = BasicCalculatedFieldReport("If {Items.Code} >= 0 Then Formula = True Else Formula = False", booleanResult: true);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)0, "zero");
        rows.Rows.Add((short)-1, "negative");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new[] { "Accept", "Review" }, Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(item => item.Value));
        using var destination = new MemoryStream();
        RdlReport.Save(definition, destination, OfficeConversionLossPolicy.Allow);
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
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)0, "source");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        Assert.Equal("Accept", Assert.Single(Assert.Single(plan.Prepare(options).Run().Pages).Items.OfType<PlacedReportText>()).Value);
        rows.Rows[0]["Items.Code"] = (short)-1;
        Assert.Equal(new[] { "Conditional heading", "Review" },
            Assert.Single(plan.Prepare(options).Run().Pages).Items.OfType<PlacedReportText>().Select(item => item.Value));

        using var destination = new MemoryStream();
        RdlReport.Save(definition, destination, OfficeConversionLossPolicy.Allow);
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
