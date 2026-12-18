using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeColor = OfficeIMO.OfficeColor;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_AddConditionalRule() {
            string filePath = Path.Combine(_directoryWithFiles, "ConditionalRule.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(5d);
                sheet.Cell(2, 1).Value(15d);
                sheet.Range("A1:A2").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "10");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var workbookPart = spreadsheet.WorkbookPart!;
                WorksheetPart wsPart = workbookPart.WorksheetParts.First();
                ConditionalFormatting? cf = wsPart.Worksheet.Elements<ConditionalFormatting>().FirstOrDefault();
                Assert.NotNull(cf);
                Assert.Equal("A1:A2", cf!.SequenceOfReferences!.InnerText);
                ConditionalFormattingRule rule = cf.Elements<ConditionalFormattingRule>().First();
                Assert.Equal(ConditionalFormatValues.CellIs, rule.Type!.Value);
                Assert.Equal(ConditionalFormattingOperatorValues.GreaterThan, rule.Operator!.Value);
                Assert.Equal("10", rule.Elements<Formula>().First().Text);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelConditionalFormat info = Assert.Single(document.Sheets[0].GetConditionalFormattingRules("A1:A3"));
                Assert.Equal(ExcelConditionalFormatType.CellIs, info.Type);
                Assert.Equal(ExcelConditionalFormattingOperator.GreaterThan, info.Operator);
                Assert.Equal(new[] { "10" }, info.Formulas);
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_RangeFluentConditionalFormatting() {
            string filePath = Path.Combine(_directoryWithFiles, "ConditionalRangeFluent.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(1d);
                sheet.Cell(2, 1).Value(2d);
                sheet.Cell(3, 1).Value(3d);
                var rules = sheet.Range("A1:A3").ConditionalFormat();
                rules.ColorScale(OfficeColor.Red, OfficeColor.Lime);
                rules.DataBar(OfficeColor.Blue);
                rules.TopBottom(1);
                rules.DuplicateValues(global::OfficeIMO.OfficeColor.Parse("FCE4D6"));
                rules.UniqueValues(global::OfficeIMO.OfficeColor.Parse("DBEAFE"));
                rules.AboveAverage(fillColor: global::OfficeIMO.OfficeColor.Parse("C6EFCE"));
                rules.AboveAverage(aboveAverage: false, equalAverage: true, fillColor: global::OfficeIMO.OfficeColor.Parse("FEE2E2"));
                rules.Text(ExcelConditionalFormatType.ContainsText, "2",global::OfficeIMO.OfficeColor.Parse("FFF2CC"));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var rules = wsPart.Worksheet.Elements<ConditionalFormatting>()
                    .SelectMany(cf => cf.Elements<ConditionalFormattingRule>())
                    .ToList();
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.ColorScale);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.DataBar);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.Top10 && rule.Rank?.Value == 1);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.DuplicateValues && rule.FormatId != null);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.UniqueValues && rule.FormatId != null);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.AboveAverage && rule.AboveAverage?.Value == true && rule.FormatId != null);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.AboveAverage && rule.AboveAverage?.Value == false && rule.EqualAverage?.Value == true && rule.FormatId != null);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.ContainsText && rule.Text?.Value == "2" && rule.FormatId != null);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document.Sheets[0];
                var rules = sheet.GetConditionalFormattingRules("A1:A3");
                ExcelConditionalFormat colorScale = Assert.Single(rules, info => info.Type == ExcelConditionalFormatType.ColorScale);
                ExcelConditionalFormat dataBar = Assert.Single(rules, info => info.Type == ExcelConditionalFormatType.DataBar);
                ExcelConditionalFormat top = Assert.Single(rules, info => info.Type == ExcelConditionalFormatType.Top10);
                ExcelConditionalFormat duplicate = Assert.Single(rules, info => info.Type == ExcelConditionalFormatType.DuplicateValues);
                ExcelConditionalFormat unique = Assert.Single(rules, info => info.Type == ExcelConditionalFormatType.UniqueValues);
                ExcelConditionalFormat above = Assert.Single(rules, info => info.Type == ExcelConditionalFormatType.AboveAverage && info.AboveAverageAbove);
                ExcelConditionalFormat below = Assert.Single(rules, info => info.Type == ExcelConditionalFormatType.AboveAverage && !info.AboveAverageAbove);
                ExcelConditionalFormat containsText = Assert.Single(rules, info => info.Type == ExcelConditionalFormatType.ContainsText);
                Assert.Equal(new OfficeColor?[] { OfficeColor.Parse("#FF0000"), OfficeColor.Parse("#00FF00") }, colorScale.ColorScaleColors);
                Assert.Equal(OfficeColor.Parse("#0000FF"), dataBar.DataBarColor);
                Assert.True(top.Priority > 0);
                Assert.Equal(1U, top.TopBottomRank);
                Assert.False(top.TopBottomBottom);
                Assert.False(top.TopBottomPercent);
                Assert.Equal(OfficeColor.Parse("#FCE4D6"), duplicate.DifferentialFillColor);
                Assert.Equal(OfficeColor.Parse("#DBEAFE"), unique.DifferentialFillColor);
                Assert.False(above.AboveAverageEqual);
                Assert.Null(above.AboveAverageStdDev);
                Assert.Equal(OfficeColor.Parse("#C6EFCE"), above.DifferentialFillColor);
                Assert.True(below.AboveAverageEqual);
                Assert.Null(below.AboveAverageStdDev);
                Assert.Equal(OfficeColor.Parse("#FEE2E2"), below.DifferentialFillColor);
                Assert.Equal("2", containsText.Text);
                Assert.Equal(ExcelConditionalFormattingOperator.ContainsText, containsText.Operator);
                Assert.Equal(OfficeColor.Parse("#FFF2CC"), containsText.DifferentialFillColor);
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_AdditionalConditionalFormattingRuleTypes() {
            string filePath = Path.Combine(_directoryWithFiles, "ConditionalAdditionalRuleTypes.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Ready");
                sheet.Cell(2, 1).Value("Blocked");
                sheet.Cell(3, 1).Value("Ready");
                sheet.Cell(1, 2).Value(1d);
                sheet.Cell(2, 2).Value(2d);
                sheet.Cell(3, 2).Value(3d);
                sheet.Cell(1, 3).Value(new System.DateTime(2026, 6, 22));
                sheet.Cell(2, 3).Value(new System.DateTime(2026, 6, 21));

                sheet.Range("A1:A3").ConditionalFormat().UniqueValues();
                sheet.Range("A1:A3").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "Ready");
                sheet.Range("D1:D3").ConditionalFormat().Blanks();
                sheet.Range("E1:E3").ConditionalFormat().Errors(containsErrors: false);
                sheet.Range("B1:B3").ConditionalFormat().AboveAverage(aboveAverage: false, equalAverage: true, standardDeviation: 1);
                sheet.Range("C1:C3").ConditionalFormat().TimePeriod(ExcelConditionalTimePeriod.Today);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var rules = wsPart.Worksheet.Elements<ConditionalFormatting>()
                    .SelectMany(cf => cf.Elements<ConditionalFormattingRule>())
                    .ToList();
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.UniqueValues);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.ContainsText && rule.Text?.Value == "Ready");
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.ContainsBlanks);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.NotContainsErrors);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.AboveAverage && rule.AboveAverage?.Value == false && rule.EqualAverage?.Value == true && rule.StdDev?.Value == 1);
                Assert.Contains(rules, rule => rule.Type?.Value == ConditionalFormatValues.TimePeriod && rule.TimePeriod?.Value == TimePeriodValues.Today);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var rules = document.Sheets[0].GetConditionalFormattingRules();
                Assert.Contains(rules, info => info.Type == ExcelConditionalFormatType.UniqueValues);
                Assert.Contains(rules, info => info.Type == ExcelConditionalFormatType.ContainsText && info.Formulas.Count == 1);
                Assert.Contains(rules, info => info.Type == ExcelConditionalFormatType.ContainsBlanks);
                Assert.Contains(rules, info => info.Type == ExcelConditionalFormatType.NotContainsErrors);
                Assert.Contains(rules, info => info.Type == ExcelConditionalFormatType.AboveAverage);
                Assert.Contains(rules, info => info.Type == ExcelConditionalFormatType.TimePeriod && info.TimePeriod == ExcelConditionalTimePeriod.Today);
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_AddConditionalIconSet() {
            string filePath = Path.Combine(_directoryWithFiles, "ConditionalIconSet.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(1d);
                sheet.Cell(2, 1).Value(2d);
                sheet.Cell(3, 1).Value(3d);
                sheet.Range("A1:A3").ConditionalFormat().IconSet(ExcelIconSet.ThreeTrafficLights1, showValue: false, reverseIconOrder: true);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var workbookPart = spreadsheet.WorkbookPart!;
                WorksheetPart wsPart = workbookPart.WorksheetParts.First();
                ConditionalFormatting? cf = wsPart.Worksheet.Elements<ConditionalFormatting>().FirstOrDefault();
                Assert.NotNull(cf);
                ConditionalFormattingRule rule = cf!.Elements<ConditionalFormattingRule>().First();
                Assert.Equal(ConditionalFormatValues.IconSet, rule.Type!.Value);
                IconSet? iconSet = rule.GetFirstChild<IconSet>();
                Assert.NotNull(iconSet);
                Assert.Equal(IconSetValues.ThreeTrafficLights1, iconSet!.IconSetValue!.Value);
                Assert.False(iconSet.ShowValue!.Value);
                Assert.True(iconSet.Reverse!.Value);
                Assert.Equal(3, iconSet.Elements<ConditionalFormatValueObject>().Count());
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelConditionalFormat info = Assert.Single(document.Sheets[0].GetConditionalFormattingRules("A1:A3"));
                Assert.Equal(ExcelConditionalFormatType.IconSet, info.Type);
                Assert.Equal(ExcelIconSet.ThreeTrafficLights1, info.IconSet);
                Assert.False(info.IconSetShowValue);
                Assert.True(info.IconSetReverse);
                Assert.Equal(3, info.IconSetThresholds.Count);
                Assert.Equal("0", info.IconSetThresholds[0].Value);
                Assert.Equal("33", info.IconSetThresholds[1].Value);
                Assert.Equal("67", info.IconSetThresholds[2].Value);
                Assert.All(info.IconSetThresholds, threshold => Assert.True(threshold.GreaterThanOrEqual));
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public async Task Test_ConditionalFormattingConcurrent() {
            string filePath = Path.Combine(_directoryWithFiles, "ConditionalConcurrent.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(1d);
                sheet.Cell(2, 1).Value(2d);
                sheet.Cell(3, 1).Value(3d);

                var tasks = new Task[] {
                    Task.Run(() => sheet.Range("A1:A3").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "2")),
                    Task.Run(() => sheet.Range("A1:A3").ConditionalFormat().ColorScale(OfficeColor.Red, OfficeColor.Blue)),
                    Task.Run(() => sheet.Range("A1:A3").ConditionalFormat().DataBar(OfficeColor.Green))
                };
                await Task.WhenAll(tasks);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var workbookPart = spreadsheet.WorkbookPart!;
                WorksheetPart wsPart = workbookPart.WorksheetParts.First();
                var formats = wsPart.Worksheet.Elements<ConditionalFormatting>().ToList();
                Assert.Contains(formats, cf => cf.Elements<ConditionalFormattingRule>().Any(r => r.Type?.Value == ConditionalFormatValues.CellIs));
                Assert.Contains(formats, cf => cf.Elements<ConditionalFormattingRule>().Any(r => r.Type?.Value == ConditionalFormatValues.ColorScale));
                Assert.Contains(formats, cf => cf.Elements<ConditionalFormattingRule>().Any(r => r.Type?.Value == ConditionalFormatValues.DataBar));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }
    }
}
