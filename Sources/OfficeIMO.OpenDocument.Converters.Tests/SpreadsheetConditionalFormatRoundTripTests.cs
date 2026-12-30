using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using System.Globalization;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class SpreadsheetConditionalFormatRoundTripTests {
    private static readonly XNamespace CalcExt = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
    private static readonly OfficeColor Fill = OfficeColor.Parse("#FFC7CE");

    [Fact]
    public void EveryKindOfConditionComesBackFromOds() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Stock list");
        for (int row = 1; row <= 5; row++) sheet.Cell(row, 1).Value(row);
        sheet.Range("A1:A5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "$C$1", null, Fill, stopIfTrue: true);
        sheet.Range("A1:A5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.NotBetween, "1.5", "3", Fill);
        sheet.Range("B2:B5").ConditionalFormat().Formula("AND(B2>1,$A2<>\"x,y\")", Fill);
        sheet.Range("D1:D5").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "say \"hi\"", Fill);
        sheet.Range("E1:E5").ConditionalFormat().Text(ExcelConditionalFormatType.BeginsWith, "a", Fill);
        sheet.Range("F1:F5").ConditionalFormat().DuplicateValues(Fill);
        sheet.Range("G1:G5").ConditionalFormat().UniqueValues(Fill);
        sheet.Range("H1:H5").ConditionalFormat().AboveAverage(aboveAverage: false, equalAverage: true, fillColor: Fill);
        sheet.Range("I1:I5").ConditionalFormat().TopBottom(10, bottom: true, percent: true, fillColor: Fill);
        sheet.Range("J1:J5").ConditionalFormat().TimePeriod(ExcelConditionalTimePeriod.LastWeek, Fill);
        int rules = sheet.GetConditionalFormattingRules().Count;

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        AssertAllConverted(result.Report, rules);
        OdsDocument ods = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
        Assert.True(ods.Validate().IsValid);
        XElement[] formats = ods.Package.GetXml("content.xml").Descendants(CalcExt + "conditional-format").ToArray();
        Assert.Equal("'Stock list'.A1:'Stock list'.A5", (string?)formats[0].Attribute(CalcExt + "target-range-address"));
        Assert.Equal(new[] { ">[.$C$1]", "not-between(1.5,3)", "formula-is(AND([.B2]>1;[.$A2]<>\"x,y\"))", "contains-text(\"say \"\"hi\"\"\")", "begins-with(\"a\")",
                "duplicate", "unique", "below-equal-average", "bottom-percent(10)" },
            formats.Elements(CalcExt + "condition").Select(condition => (string?)condition.Attribute(CalcExt + "value")));
        Assert.Equal("last-week", (string?)Assert.Single(formats.Elements(CalcExt + "date-is")).Attribute(CalcExt + "date"));

        ExcelConditionalFormat[] restored = Reopen(ods);
        ExcelConditionalFormat[] expected = sheet.GetConditionalFormattingRules().OrderBy(rule => rule.Priority).ToArray();
        Assert.Equal(expected.Select(Describe), restored.Select(Describe));
        Assert.All(restored, rule => Assert.Equal(Fill, rule.DifferentialFillColor));
    }

    [Fact]
    public void OverlappingRangesKeepTheOrderOfTheirRules() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value(row);
        // The rules of C1:C3 meet no others, so theirs stay together.
        foreach ((string range, string bound) in new[] { ("A1:A3", "1"), ("C1:C3", "2"), ("A2:A3", "3"), ("A1:A3", "4"), ("C1:C3", "5") })
            sheet.Range(range).ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, bound, null, Fill);

        OdsDocument ods = OdsDocument.Load(new MemoryStream(source.ConvertToOdsWithEvidence().Value.ToBytes()));
        Assert.Equal(new[] { ">1", ">2 >5", ">3", ">4" }, ods.Package.GetXml("content.xml").Descendants(CalcExt + "conditional-format")
            .Select(format => string.Join(" ", format.Elements().Select(condition => (string?)condition.Attribute(CalcExt + "value")))));
        OdfStyle second = ods.Styles.Find(OdfStyleFamily.TableCell, ods.Sheets.Single().Cell(1, 0).StyleName!)!;
        Assert.Equal(new[] { "cell-content()>1", "cell-content()>3", "cell-content()>4" }, second.ConditionalMaps.Select(map => map.Condition));
        Assert.Equal(new[] { "A1:A3 1", "A2:A3 3", "A1:A3 4" }, Reopen(ods).Where(rule => rule.Range.StartsWith("A", StringComparison.Ordinal))
            .Select(rule => rule.Range + " " + rule.Formulas[0]));
    }

    [Fact]
    public void ScalesBarsAndIconsComeBackFromOds() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        for (int row = 1; row <= 5; row++) for (int column = 1; column <= 4; column++) sheet.Cell(row, column).Value(row * column);
        sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
            Range = "A1:A5 F1", Type = ExcelConditionalFormatType.ColorScale,
            ColorScaleColors = new OfficeColor?[] { OfficeColor.Parse("#F8696B"), OfficeColor.Parse("#FFEB84"), OfficeColor.Parse("#63BE7B") },
            ColorScaleThresholds = new[] {
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Minimum },
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Formula, Value = "$B$1*2" },
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Percentile, Value = "90" }
            }
        });
        sheet.Range("B1:B5").ConditionalFormat().DataBar(OfficeColor.Parse("#638EC6"));
        sheet.Range("C1:C5").ConditionalFormat().IconSet(ExcelIconSet.FourRating, showValue: false, numberThresholds: new[] { 0D, 2D, 5D, 9D });
        sheet.Range("D1:D5").ConditionalFormat().IconSet(ExcelIconSet.ThreeArrows, reverseIconOrder: true);

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        // The format of LibreOffice has no reversed icon set.
        Assert.Contains(result.Report.Mappings, mapping => mapping is { Feature: "conditional-formatting", Status: OdfConversionMappingStatus.Unsupported, Count: 1 });
        OdsDocument ods = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
        Assert.True(ods.Validate().IsValid);
        XElement bar = Assert.Single(ods.Package.GetXml("content.xml").Descendants(CalcExt + "data-bar"));
        Assert.Equal("#638ec6", (string?)bar.Attribute(CalcExt + "positive-color"));
        Assert.Equal(new[] { "minimum", "maximum" }, bar.Elements().Select(entry => (string?)entry.Attribute(CalcExt + "type")));

        ExcelConditionalFormat[] restored = Reopen(ods);
        ExcelConditionalFormat scale = Assert.Single(restored, rule => rule.Type == ExcelConditionalFormatType.ColorScale);
        Assert.Equal("A1:A5 F1", scale.Range);
        Assert.Equal(new[] { "#F8696B", "#FFEB84", "#63BE7B" }, scale.ColorScaleColors.Select(color => color.ToString()));
        Assert.Equal(new[] { null, "$B$1*2", "90" }, scale.ColorScaleThresholds.Select(threshold => threshold.Value));
        // Excel keeps a data bar twice: for every version, and with the settings of the newer ones.
        ExcelConditionalFormat[] bars = restored.Where(rule => rule.Type == ExcelConditionalFormatType.DataBar).ToArray();
        Assert.Equal(new[] { ExcelConditionalFormattingSource.Standard, ExcelConditionalFormattingSource.Office2010Extension }, bars.Select(rule => rule.Source).OrderBy(origin => origin));
        Assert.All(bars, rule => Assert.Equal("#638EC6", rule.DataBarColor.ToString()));
        ExcelConditionalFormat icons = Assert.Single(restored, rule => rule.Type == ExcelConditionalFormatType.IconSet);
        Assert.Equal(ExcelIconSet.FourRating, icons.IconSet);
        Assert.False(icons.IconSetShowValue);
        Assert.Equal(new[] { "0", "2", "5", "9" }, icons.IconSetThresholds.Select(threshold => threshold.Value));
    }

    [Fact]
    public void AveragesWithStandardDeviationsBecomeFormulas() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        foreach ((bool above, string range) in new[] { (true, "B2:B9"), (false, "D4:D5 C3") })
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Range = range, Type = ExcelConditionalFormatType.AboveAverage, AboveAverageAbove = above, AboveAverageStdDev = 2, DifferentialFillColor = Fill
            });

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        AssertAllConverted(conversion.Report, 2);
        using ExcelDocument back = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes())).ToExcel();
        // Excel measures the deviation of all values and marks a value on the bound too.
        Assert.Equal(new[] {
            "AND(ISNUMBER(B2),B2>=AVERAGE($B$2:$B$9)+2*STDEVP($B$2:$B$9))",
            "AND(ISNUMBER(C3),C3<=AVERAGE($D$4:$D$5,$C$3:$C$3)-2*STDEVP($D$4:$D$5,$C$3:$C$3))"
        }, back["Data"].GetConditionalFormattingRules().Select(static rule => rule.Formulas.Single()));
    }

    [Theory]
    [InlineData("C4 B2")]
    [InlineData("B4 C2")]
    public void RulesOnSeveralAreasKeepTheirReferences(string areas) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Range(areas).ConditionalFormat().Formula("F10=1", Fill);
        sheet.Range(areas).Validation().CustomFormula("F10=1");

        OdsDocument ods = OdsDocument.Load(new MemoryStream(source.ConvertToOdsWithEvidence().Value.ToBytes()));
        // The first area is not where the formulas count from.
        XAttribute stated = ods.Package.GetXml("content.xml").Descendants(CalcExt + "condition").Attributes(CalcExt + "base-cell-address").Single();
        Assert.Equal("Data.B2", stated.Value);
        OdsValidation validation = Assert.Single(ods.Validations);
        Assert.Equal("$'Data'.$B$2", validation.BaseCellAddress);

        // ODF can state the formulas for any other cell, here for one three rows and two columns away.
        AssertRules("F10=1");
        stated.Value = "Data.D5";
        validation.BaseCellAddress = "$'Data'.$D$5";
        ods.Package.MarkXmlDirty("content.xml");
        AssertRules("D7=1");

        void AssertRules(string formula) {
            using ExcelDocument excel = OdsDocument.Load(new MemoryStream(ods.ToBytes())).ToExcel();
            ExcelSheet restored = excel["Data"];
            string[] cells = areas.Split(' ').OrderBy(static cell => cell, StringComparer.Ordinal).ToArray();
            ExcelConditionalFormat format = Assert.Single(restored.GetConditionalFormattingRules());
            ExcelDataValidation rule = Assert.Single(restored.GetDataValidations());
            Assert.Equal(cells, format.Range.Split(' ').OrderBy(static cell => cell, StringComparer.Ordinal));
            Assert.Equal(cells, rule.Ranges.OrderBy(static cell => cell, StringComparer.Ordinal));
            Assert.Equal(new[] { formula, formula }, new[] { format.Formulas.Single(), rule.Formula1 });
        }
    }

    [Fact]
    public void ListedVisualFormatsAndDatesOfASheetBecomeExcelRules() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Sheet1");
        source.Styles.CreateNamed("Bad", OdfStyleFamily.TableCell).BackgroundColor = Fill;
        sheet.Cell(0, 0).SetNumber(1);
        XDocument content = source.Package.GetXml("content.xml");
        content.Descendants().Single(element => element.Name.LocalName == "table").Add(XElement.Parse(
            $"<c:conditional-formats xmlns:c='{CalcExt}'>" +
            "<c:conditional-format c:target-range-address='Sheet1.A1:Sheet1.A9'><c:condition c:apply-style-name='Bad' c:value='above-average(' c:base-cell-address='Sheet1.A1'/></c:conditional-format>" +
            "<c:conditional-format c:target-range-address='Sheet1.A1:Sheet1.A9'><c:data-bar c:negative-color='#ffff00' c:axis-position='middle' c:positive-color='#00ff00' c:axis-color='#000080'>" +
            "<c:formatting-entry c:value='0' c:type='auto-minimum'/><c:formatting-entry c:value='=2*[.B1]' c:type='formula'/></c:data-bar></c:conditional-format>" +
            "<c:conditional-format c:target-range-address='Sheet1.B1:Sheet1.B9'><c:icon-set c:icon-set-type='3Stars'><c:formatting-entry c:value='0' c:type='percent'/>" +
            "<c:formatting-entry c:value='33' c:type='percent'/><c:formatting-entry c:value='66' c:type='percent' c:greater_equal='false'/></c:icon-set></c:conditional-format>" +
            "<c:conditional-format c:target-range-address='Sheet1.C1:Sheet1.C9'><c:date-is c:style='Bad' c:date='last-7-days'/><c:date-is c:style='Bad' c:date='this-year'/></c:conditional-format>" +
            "<c:conditional-format c:target-range-address='Sheet1.D1:Sheet1.D9'><c:color-scale><c:color-scale-entry c:value='0' c:type='minimum' c:color='#ff0000'/></c:color-scale></c:conditional-format>" +
            "</c:conditional-formats>"));
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument excel = result.Value;
        Assert.Contains(result.Report.Mappings, mapping => mapping is { Feature: "conditional-formatting", Status: OdfConversionMappingStatus.Approximated, Count: 5 });
        // A scale needs two colors.
        Assert.Contains(result.Report.Mappings, mapping => mapping is { Feature: "conditional-formatting", Status: OdfConversionMappingStatus.Unsupported, Count: 1 });
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(excel.ToBytes()));
        Assert.Empty(reopened.ValidateDocument());
        IReadOnlyList<ExcelConditionalFormat> rules = reopened.Sheets.Single().GetConditionalFormattingRules();
        ExcelConditionalFormat bar = Assert.Single(rules, rule => rule.Type == ExcelConditionalFormatType.DataBar && rule.Source == ExcelConditionalFormattingSource.Office2010Extension);
        Assert.Equal(ExcelDataBarAxisPosition.Middle, bar.DataBarAxisPosition);
        Assert.Equal("#FFFF00", bar.DataBarNegativeColor.ToString());
        Assert.Equal(new[] { ExcelConditionalFormatThresholdType.AutoMinimum, ExcelConditionalFormatThresholdType.Formula }, bar.DataBarThresholds.Select(threshold => threshold.Type));
        Assert.Equal("2*B1", bar.DataBarThresholds[1].Value);
        ExcelConditionalFormat ordinary = Assert.Single(rules, rule => rule.Type == ExcelConditionalFormatType.DataBar && rule.Source == ExcelConditionalFormattingSource.Standard);
        Assert.Equal(ExcelConditionalFormatThresholdType.Minimum, ordinary.DataBarThresholds[0].Type);
        // The condition stops Excel at the first true rule, so the bar on the same cells has to come before it.
        ExcelConditionalFormat average = Assert.Single(rules, rule => rule.Type == ExcelConditionalFormatType.AboveAverage);
        Assert.True(ordinary.Priority < average.Priority);
        ExcelConditionalFormat stars = Assert.Single(rules, rule => rule.Type == ExcelConditionalFormatType.IconSet);
        Assert.Equal(ExcelIconSet.ThreeStars, stars.IconSet);
        Assert.Equal(new[] { true, true, false }, stars.IconSetThresholds.Select(threshold => threshold.GreaterThanOrEqual));
        Assert.Equal(ExcelConditionalTimePeriod.Last7Days, Assert.Single(rules, rule => rule.Type == ExcelConditionalFormatType.TimePeriod).TimePeriod);
        Assert.Equal("AND(ISNUMBER(C1),YEAR(C1)=YEAR(TODAY()))", Assert.Single(rules, rule => rule.Type == ExcelConditionalFormatType.Expression).Formulas.Single());
    }

    [Fact]
    public void ConditionsOfWholeColumnsKeepTheOdsSmall() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value(5).Bold();
        sheet.Cell(3, 1).Value(7);
        for (int rule = 0; rule < 40; rule++)
            sheet.Range("A1:A1048576").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.Equal, rule.ToString(CultureInfo.InvariantCulture), null, Fill);

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        AssertAllConverted(result.Report, 40);
        XDocument content = result.Value.Package.GetXml("content.xml");
        Assert.Equal(40, Assert.Single(content.Descendants(CalcExt + "conditional-format")).Elements().Count());
        Assert.InRange(content.Descendants().Count(element => element.Name.LocalName == "table-cell"), 2, 10);
        // Applications that know only the maps of cell styles find the conditions on the cells in use, next to their own look.
        OdfStyle style = result.Value.Styles.Find(OdfStyleFamily.TableCell, result.Value.Sheets[0].Cell(0, 0).StyleName!)!;
        Assert.True(style.Bold);
        Assert.Equal(40, style.ConditionalMaps.Count);
    }

    private static ExcelConditionalFormat[] Reopen(OdsDocument ods) {
        using ExcelDocument converted = ods.ToExcel();
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(converted.ToBytes()));
        Assert.Empty(reopened.ValidateDocument());
        return reopened.Sheets.Single().GetConditionalFormattingRules().OrderBy(rule => rule.Priority).ToArray();
    }

    private static string Describe(ExcelConditionalFormat rule) => string.Join("|", rule.Range, rule.Type, rule.Operator, rule.Text, rule.TimePeriod, string.Join(",", rule.Formulas),
        rule.TopBottomRank, rule.TopBottomBottom, rule.TopBottomPercent, rule.AboveAverageAbove, rule.AboveAverageEqual);

    private static void AssertAllConverted(OdfConversionReport report, int rules) {
        Assert.Contains(report.Mappings, mapping => mapping is { Feature: "conditional-formatting", Status: OdfConversionMappingStatus.Approximated } && mapping.Count == rules);
        Assert.DoesNotContain(report.Mappings, mapping => mapping is { Feature: "conditional-formatting", Status: OdfConversionMappingStatus.Unsupported });
    }

    [Fact]
    public void ListedBarKeepsTheConditionsOfTheCellStylesAndItsLengths() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Sheet1");
        source.Styles.CreateNamed("Bad", OdfStyleFamily.TableCell).BackgroundColor = Fill;
        source.Styles.CreateNamed("Mapped", OdfStyleFamily.TableCell).AddConditionalMap("cell-content()>5", "Bad");
        sheet.Cell(0, 0).SetNumber(7);
        sheet.Cell(0, 0).StyleName = "Mapped";
        XDocument content = source.Package.GetXml("content.xml");
        content.Descendants().Single(element => element.Name.LocalName == "table").Add(XElement.Parse(
            $"<c:conditional-formats xmlns:c='{CalcExt}'><c:conditional-format c:target-range-address='Sheet1.A1:Sheet1.A1'>" +
            "<c:data-bar c:min-length='20' c:max-length='70' c:positive-color='#00ff00'><c:formatting-entry c:value='0' c:type='minimum'/><c:formatting-entry c:value='0' c:type='maximum'/></c:data-bar>" +
            "</c:conditional-format></c:conditional-formats>"));
        source.Package.MarkXmlDirty("content.xml");

        using ExcelDocument excel = source.ToExcel();
        IReadOnlyList<ExcelConditionalFormat> rules = excel.Sheets.Single().GetConditionalFormattingRules();
        Assert.Contains(rules, rule => rule.Type == ExcelConditionalFormatType.CellIs);
        ExcelConditionalFormat[] bars = rules.Where(rule => rule.Type == ExcelConditionalFormatType.DataBar).ToArray();
        Assert.Equal(2, bars.Length);
        Assert.All(bars, rule => Assert.Equal((20U, 70U), (rule.DataBarMinimumLength, rule.DataBarMaximumLength)));
        // Without a color of their own, negative values keep the color of the bar.
        Assert.Contains(bars, rule => rule.DataBarNegativeColorSameAsPositive == true && rule.DataBarNegativeColor == null);
        Assert.Equal("#00ff00", (string?)Assert.Single(excel.ToOds().Package.GetXml("content.xml").Descendants(CalcExt + "data-bar")).Attribute(CalcExt + "negative-color"));

        using ExcelDocument ordinary = ExcelDocument.Create();
        ordinary.AddSheet("Data").AddConditionalFormattingRule(new ExcelConditionalFormat {
            Source = ExcelConditionalFormattingSource.Standard, Type = ExcelConditionalFormatType.DataBar, Range = "A1:A3", DataBarColor = Fill,
            DataBarMinimumLength = 20, DataBarMaximumLength = 70,
            DataBarThresholds = new[] {
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Minimum },
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Maximum }
            }
        });
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(ordinary.ToBytes()));
        Assert.Empty(reopened.ValidateDocument());
        XElement bar = Assert.Single(reopened.ToOds().Package.GetXml("content.xml").Descendants(CalcExt + "data-bar"));
        Assert.Equal("20", (string?)bar.Attribute(CalcExt + "min-length"));
        Assert.Equal("70", (string?)bar.Attribute(CalcExt + "max-length"));
    }
}
