using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class SpreadsheetCustomValidationConversionTests {
    [Fact]
    public void RelativeCellComparisonRoundTripsWithItsBaseCell() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data Set");
        sheet.Range("C5:C7").Validation().CustomFormula("C5>0", allowBlank: false, errorTitle: "Positive", errorMessage: "Enter a positive number.");

        OdfConversionResult<OdsDocument> toOds = source.ConvertToOdsWithEvidence();
        OdsDocument ods = OdsDocument.Load(new MemoryStream(toOds.Value.ToBytes()));
        Assert.True(ods.Validate().IsValid);
        OdsValidation validation = Assert.Single(ods.Validations);
        Assert.Equal("of:is-true-formula([.C5]>0)", validation.Condition);
        Assert.Equal("$'Data Set'.$C$5", validation.BaseCellAddress);
        Assert.False(validation.AllowEmptyCell);
        Assert.DoesNotContain(toOds.Report.Mappings, mapping => mapping.Feature == "validations"
            && mapping.Status == OdfConversionMappingStatus.Unsupported);

        OdfConversionResult<ExcelDocument> toExcel = ods.ConvertToExcelWithEvidence();
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(toExcel.Value.ToBytes()));
        ExcelDataValidation result = Assert.Single(reopened.Sheets.Single().GetDataValidations());
        Assert.Equal(ExcelDataValidationType.Custom, result.Type);
        Assert.Equal("C5>0", result.Formula1);
        Assert.Equal("C5:C7", result.Range);
        Assert.False(result.AllowBlank);
        Assert.Equal("Positive", result.ErrorTitle);
        Assert.Equal("Enter a positive number.", result.Error);
        Assert.DoesNotContain(toExcel.Report.Mappings, mapping => mapping.Feature == "validations"
            && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void ListsFromCellsAndFormulaOperandsRoundTrip() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        ExcelSheet lists = source.AddSheet("My lists");
        lists.Cell(1, 1).Value("Open");
        lists.Cell(2, 1).Value("Closed");
        source.SetNamedRange("States", "'My lists'!$A$1:$A$2");
        sheet.CreateDataValidationListRange("A1 C1", "$A$1:$A$2", "My lists");
        sheet.CreateDataValidationListNamedRange("B1", "States");
        sheet.AddFormulaDataValidation("D2:D9", ExcelDataValidationType.Whole, ExcelDataValidationOperator.Between, "$A$1", "SUM(B2:C2)", true);
        sheet.AddFormulaDataValidation("E1", ExcelDataValidationType.Date, ExcelDataValidationOperator.GreaterThan, "TODAY()", null, true);
        sheet.Range("F2:F9").Validation().CustomFormula("COUNTIF($F$2:$F$9,F2)=1");
        sheet.Range("G1").Validation().CustomFormula("'My lists'!A1>0");
        // Excel does not say which of the two ranges the relative cell counts from.
        sheet.Range("H1 H3").Validation().CustomFormula("H1>0");

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.Contains(result.Report.Mappings, mapping => mapping is { Feature: "validations", Status: OdfConversionMappingStatus.Unsupported, Count: 1 });
        OdsDocument ods = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
        Assert.True(ods.Validate().IsValid);
        Assert.Contains("of:cell-content-is-in-list([$'My lists'.$A$1:$'My lists'.$A$2])", ods.Validations.Select(rule => rule.Condition));

        using ExcelDocument back = ods.ToExcel();
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(back.ToBytes()));
        Assert.Empty(reopened.ValidateDocument());
        Assert.Equal(sheet.GetDataValidations().Where(rule => rule.Ranges[0] != "H1").Select(Describe).OrderBy(text => text, StringComparer.Ordinal),
            reopened["Data"].GetDataValidations().Select(Describe).OrderBy(text => text, StringComparer.Ordinal));

        static string Describe(ExcelDataValidation rule) => string.Join("|", rule.Type, rule.Operator, string.Join(" ", rule.Ranges.OrderBy(range => range, StringComparer.Ordinal)), rule.Formula1?.TrimStart('='), rule.Formula2);
    }

    [Theory]
    [InlineData("D4<>\"\"")]
    [InlineData("D4<E4")]
    [InlineData("D4>=-1")]
    [InlineData("D4<+2.5")]
    [InlineData("(D4)>0")]
    [InlineData("D4>(0)")]
    [InlineData("(D4>0)")]
    [InlineData("AND(D4>0,D4<10)")]
    [InlineData("OR(D4=\"\",AND(D4>=-1,D4<=1))")]
    [InlineData("NOT(D4=\"\")")]
    [InlineData("AND(D4>0,NOT(OR(D4=5,D4=10)))")]
    [InlineData("ISBLANK(D4)")]
    [InlineData("ISNUMBER(D4)")]
    [InlineData("ISTEXT(D4)")]
    [InlineData("AND(ISNUMBER(D4),NOT(ISBLANK(E4)))")]
    public void TextAndCellComparisonOperandsRoundTrip(string formula) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Range("D4").Validation().CustomFormula(formula);

        OdfConversionResult<OdsDocument> toOds = source.ConvertToOdsWithEvidence();
        OdsDocument ods = OdsDocument.Load(new MemoryStream(toOds.Value.ToBytes()));
        Assert.Single(ods.Validations);
        Assert.True(ods.Validate().IsValid);
        OdfConversionResult<ExcelDocument> toExcel = ods.ConvertToExcelWithEvidence();
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(toExcel.Value.ToBytes()));
        Assert.Equal(formula, Assert.Single(reopened.Sheets.Single().GetDataValidations()).Formula1);
    }

    [Fact]
    public void OdsCustomRuleWithoutMatchingBaseCellRemainsExplicitLoss() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        OdsValidation validation = source.AddValidation("Custom",
            OdsValidationConditionSyntax.CreateFormula("[.A1]>0"));
        validation.BaseCellAddress = "$'Other'.$A$1";
        sheet.Cell(0, 0).ValidationName = validation.Name;

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        Assert.Empty(result.Value.Sheets.Single().GetDataValidations());
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "validations"
            && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void MalformedCustomComparisonRemainsExplicitLoss() {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data").Range("C5").Validation().CustomFormula("C5>0()");

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.Empty(result.Value.Validations);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "validations"
            && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Theory]
    [InlineData("C5>")]
    [InlineData("SUM(C5 1)>0")]
    [InlineData("SUM(Table1[Amount])>0")]
    [InlineData("AND(C5>0,C5> DATE(99,1,1))")]
    public void CustomFormulaWithoutOdfFormRemainsExplicitLoss(string formula) {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data").Range("C5").Validation().CustomFormula(formula);

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.Empty(result.Value.Validations);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "validations"
            && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void ConstantsBesideFormulasFollowTheRulesOfConstants() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        source.AddSheet("Limits)");
        string[] conditions = {
            "of:cell-content-is-date() and cell-content-is-between(DATE(2024;1;1),[.$A$1])",
            // The two formats read a year of two digits differently.
            "of:cell-content-is-date() and cell-content-is-between(DATE (99;1;1),[.$A$1])",
            "of:cell-content-is-date() and cell-content()>DATE(99;1;1)+[.$A$1]",
            "of:is-true-formula([.$B$1]>DATE(99;1;1))",
            "of:cell-content-is-decimal-number() and cell-content-is-between([$'Limits)'.$A$1],10)"
        };
        for (int index = 0; index < conditions.Length; index++) {
            OdsValidation rule = source.AddValidation("Rule" + index, OdsValidationConditionSyntax.CreateFormula("1=1"));
            rule.Condition = conditions[index];
            sheet.Cell(index, 1).SetNumber(1);
            sheet.Cell(index, 1).ValidationName = rule.Name;
        }

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument excel = result.Value;
        Assert.Contains(result.Report.Mappings, mapping => mapping is { Feature: "validations", Status: OdfConversionMappingStatus.Unsupported, Count: 3 });
        Assert.Equal(new[] { "B1|DATE(2024,1,1)|$A$1", "B5|'Limits)'!$A$1|10" }, excel["Data"].GetDataValidations()
            .Select(rule => string.Join("|", rule.Range, rule.Formula1?.TrimStart('='), rule.Formula2?.TrimStart('='))).OrderBy(text => text, StringComparer.Ordinal));
    }

    [Fact]
    public void ExcelConstantsWithAnEqualsSignStayConstants() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.AddFormulaDataValidation("A1", ExcelDataValidationType.Whole, ExcelDataValidationOperator.GreaterThan, "=5", null, true);
        // Neither is a whole number or a date that both formats read alike.
        sheet.AddFormulaDataValidation("A2", ExcelDataValidationType.Whole, ExcelDataValidationOperator.GreaterThan, "=1.5", null, true);
        sheet.AddFormulaDataValidation("A3", ExcelDataValidationType.Date, ExcelDataValidationOperator.GreaterThan, "= DATE(99,1,1)", null, true);

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.EndsWith(">5", Assert.Single(result.Value.Validations).Condition);
        Assert.Contains(result.Report.Mappings, mapping => mapping is { Feature: "validations", Status: OdfConversionMappingStatus.Unsupported, Count: 2 });
    }

    [Fact]
    public void RelativeRuleOnBlankCellsWithAColumnStyleKeepsItsRange() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        source.Styles.CreateNamed("Yellow", OdfStyleFamily.TableCell).BackgroundColor = OfficeIMO.OfficeColor.Parse("#FFFF00");
        sheet.Column(0).DefaultCellStyleName = "Yellow";
        OdsValidation rule = source.AddValidation("Relative", OdsValidationConditionSyntax.CreateFormula("[.B1]>0"));
        rule.BaseCellAddress = "$'Data'.$A$1";
        sheet.Cell(0, 0).ValidationName = rule.Name;
        sheet.Cell(1, 1).SetNumber(1);
        source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-row").First().SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 3);
        source.Package.MarkXmlDirty("content.xml");
        source = OdsDocument.Load(new MemoryStream(source.ToBytes()));

        using ExcelDocument excel = source.ToExcel();
        Assert.Equal("A1:A3", Assert.Single(excel["Data"].GetDataValidations()).Range);
    }
}
