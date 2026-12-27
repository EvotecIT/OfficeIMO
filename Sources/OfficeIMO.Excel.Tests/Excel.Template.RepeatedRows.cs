using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private static Dictionary<string, object?>[] TemplateAmounts(params int[] amounts) =>
            amounts.Select(amount => new Dictionary<string, object?> { ["Name"] = "Item " + amount, ["Amount"] = amount }).ToArray();

        private static ExcelSheet AddAmountTemplate(ExcelDocument document) {
            ExcelSheet sheet = document.AddSheet("Invoice");
            sheet.Cell(1, 1).Value("Name");
            sheet.Cell(1, 2).Value("Amount");
            sheet.Cell(2, 1).Value("{{Name}}");
            sheet.Cell(2, 2).Value("{{Amount}}");
            return sheet;
        }

        private static void InspectTemplateOutput(ExcelDocument document, Action<WorkbookPart, Func<string, string, Cell>> inspect) {
            using var stream = new MemoryStream();
            document.Save(stream);
            stream.Position = 0;
            using SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false);
            WorkbookPart workbook = package.WorkbookPart!;
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(package));
            inspect(workbook, (sheet, address) => GetWorksheetPartByNameForTemplateTests(package, sheet).Worksheet!
                .Descendants<Cell>().Single(cell => cell.CellReference == address));
        }

        [Theory]
        [InlineData("SUM(B2)", "SUM(B2:B4)")]
        [InlineData("SUM(B2:B2)", "SUM(B2:B4)")]
        [InlineData("SUM(B1:B2)", "SUM(B1:B4)")]
        [InlineData("SUM($B$2)", "SUM($B$2:$B$4)")]
        [InlineData("SUBTOTAL(9,Invoice!B$2)", "SUBTOTAL(9,Invoice!B$2:B$4)")]
        [InlineData("SUMIF(A2,\"Item*\",B2)", "SUMIF(A2:A4,\"Item*\",B2:B4)")]
        public void Test_ExcelTemplate_TotalBelowRepeatedRowCoversEveryCopy(string template, string expected) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(3, 2).Formula(template);

            sheet.ApplyTemplateRows(2, TemplateAmounts(1, 2, 3));
            document.Calculate();

            Assert.Equal(6d, sheet.Cell(5, 2).GetValue<double>());
            InspectTemplateOutput(document, (_, cell) => {
                Assert.Equal(expected, cell("Invoice", "B5").CellFormula!.Text);
                Assert.Equal(new[] { "1", "2", "3" }, new[] { "B2", "B3", "B4" }.Select(address => cell("Invoice", address).CellValue!.Text));
                Assert.All(new[] { "B2", "B3", "B4" }, address => Assert.True(cell("Invoice", address).DataType is null || cell("Invoice", address).DataType! == CellValues.Number));
            });
        }

        [Theory]
        [InlineData("B2*2")]
        [InlineData("SUM(B2*2)")]
        [InlineData("ROUND(B2,1)")]
        [InlineData("IF(B2>0,B2,0)")]
        [InlineData("SUMIF(A1:A1,B2)")]
        [InlineData("INDEX(B2,1)")]
        public void Test_ExcelTemplate_PlainReferenceToRepeatedRowKeepsItsCell(string formula) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(3, 2).Formula(formula);

            sheet.ApplyTemplateRows(2, TemplateAmounts(1, 2, 3));

            InspectTemplateOutput(document, (_, cell) => Assert.Equal(formula, cell("Invoice", "B5").CellFormula!.Text));
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatedFormulasShareTotalsAndKeepRunningRanges() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(2, 3).Formula("B2/B3");
            sheet.Cell(2, 4).Formula("SUM(B$2:B2)");
            sheet.Cell(2, 5).Formula("B2/SUM($B$2:$B$2)");
            sheet.Cell(2, 6).Formula("SUM(B2:B$2)");
            sheet.Cell(3, 2).Formula("SUM(B2)");

            sheet.ApplyTemplateRows(2, TemplateAmounts(1, 2, 5));
            document.Calculate();

            Assert.Equal(0.25, sheet.Cell(3, 3).GetValue<double>());
            Assert.Equal(3d, sheet.Cell(3, 4).GetValue<double>());
            Assert.Equal(0.25, sheet.Cell(3, 5).GetValue<double>());
            Assert.Equal(8d, sheet.Cell(4, 4).GetValue<double>());
            Assert.Equal(3d, sheet.Cell(3, 6).GetValue<double>());
            InspectTemplateOutput(document, (_, cell) => Assert.Equal("SUM(B4:B$2)", cell("Invoice", "F4").CellFormula!.Text));
        }

        [Fact]
        public void Test_ExcelTemplate_CalculatedColumnsOfOtherTablesCoverEveryCopy() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(1, 3).Value("Share");
            sheet.AddTable("A1:C2", hasHeaderRow: true, name: "Lines", style: ExcelTableStyle.TableStyleMedium2);
            sheet.Table("Lines").CalculatedColumn("Share", "B2/SUM($B$2)");
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).Value("Name");
            summary.Cell(1, 2).Value("Total");
            summary.Cell(2, 1).Value("First");
            summary.AddTable("A1:B2", hasHeaderRow: true, name: "Totals", style: ExcelTableStyle.TableStyleMedium2);
            summary.Table("Totals").CalculatedColumn("Total", "SUM(Invoice!$B$2)");

            sheet.ApplyTemplateRows(2, TemplateAmounts(1, 2, 3));
            summary.ResizeTable("Totals", "A1:B3");
            document.Calculate();

            Assert.Equal(6d, summary.Cell(2, 2).GetValue<double>());
            Assert.Equal(6d, summary.Cell(3, 2).GetValue<double>());
            InspectTemplateOutput(document, (workbook, _) => Assert.Equal(new[] { "B2/SUM($B$2)", "SUM(Invoice!$B$2:$B$4)" },
                workbook.WorksheetParts.SelectMany(part => part.TableDefinitionParts).SelectMany(part => part.Table!.Descendants<CalculatedColumnFormula>())
                    .Select(formula => formula.Text).OrderBy(text => text, StringComparer.Ordinal)));
        }

        [Fact]
        public void Test_ExcelTemplate_NamesChartsRulesAndOtherSheetsCoverEveryCopy() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).Formula("SUM(Invoice!$B$2)");
            summary.Cell(2, 1).Formula("SUM(B2)");
            document.SetNamedRange("Amounts", "'Invoice'!$A$2:$B$2", save: false);
            document.SetNamedRange("FirstAmount", "'Invoice'!$B$2", save: false);
            sheet.PageSetup.PrintArea = "A1:B2";
            sheet.Range("B2").ConditionalFormat().Formula("$B2=MAX($B$2:$B$2)");
            sheet.Range("B2").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 0);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions { Row = 6, Column = 4, HasHeaders = true });

            sheet.ApplyTemplateRows(2, TemplateAmounts(1, 2, 3));

            InspectTemplateOutput(document, (workbook, cell) => {
                Assert.Equal("SUM(Invoice!$B$2:$B$4)", cell("Summary", "A1").CellFormula!.Text);
                Assert.Equal("SUM(B2)", cell("Summary", "A2").CellFormula!.Text);
                var names = workbook.Workbook!.DefinedNames!.Elements<DefinedName>().ToDictionary(name => name.Name!.Value!, name => name.Text);
                Assert.Equal("'Invoice'!$A$2:$B$4", names["Amounts"]);
                Assert.Equal("'Invoice'!$B$2", names["FirstAmount"]);
                Assert.EndsWith("$A$1:$B$4", names["_xlnm.Print_Area"]);
                WorksheetPart part = workbook.WorksheetParts.Single(candidate => candidate.DrawingsPart != null);
                ConditionalFormatting rule = Assert.Single(part.Worksheet!.Elements<ConditionalFormatting>());
                Assert.Equal("B2:B4", rule.SequenceOfReferences!.InnerText);
                Assert.Equal("$B2=MAX($B$2:$B$4)", rule.Descendants<Formula>().Single().Text);
                Assert.Equal("B2:B4", part.Worksheet!.Descendants<DataValidation>().Single().SequenceOfReferences!.InnerText);
                string[] data = part.DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<C.Formula>().Select(formula => formula.Text).ToArray();
                Assert.Contains("'Invoice'!$A$2:$A$4", data);
                Assert.Contains("'Invoice'!$B$2:$B$4", data);
                Assert.Contains("'Invoice'!$B$1", data);
            });
        }

        [Fact]
        public void Test_ExcelTemplate_WholeCellValuesAreTypedAndKeepTheCellFormat() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Values");
            sheet.Cell(1, 1).Value("{{Amount}}").NumberFormat("0.000");
            sheet.Cell(2, 1).Value("{{Date}}").NumberFormat("dd.mm.yyyy");
            sheet.Cell(3, 1).Value("{{Paid}}");
            sheet.Cell(4, 1).Value("{{Amount:0.0}}");
            sheet.Cell(5, 1).Value("{{Date:MMMM yyyy}}");
            sheet.Cell(6, 1).Value("Paid {{Amount}}");
            sheet.Cell(7, 1).Value("{{Text}}");
            sheet.Cell(8, 1).Value("{{Date}}").NumberFormat("hh:mm:ss");

            sheet.ApplyTemplate(new Dictionary<string, object?> {
                ["Amount"] = 12.5m, ["Date"] = new DateTime(2026, 5, 21), ["Paid"] = true, ["Text"] = "007"
            }, System.Globalization.CultureInfo.InvariantCulture);

            InspectTemplateOutput(document, (workbook, cell) => {
                Assert.Equal("12.5", cell("Values", "A1").CellValue!.Text);
                Assert.Equal("0.000", FormatOf("A1"));
                Assert.Equal(new DateTime(2026, 5, 21).ToOADate(), double.Parse(cell("Values", "A2").CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
                Assert.Equal("dd.mm.yyyy", FormatOf("A2"));
                Assert.Equal("hh:mm:ss", FormatOf("A8"));
                Assert.Equal(CellValues.Boolean, cell("Values", "A3").DataType!.Value);
                Assert.Equal("12.5", cell("Values", "A4").CellValue!.Text);
                Assert.Equal("0.0", FormatOf("A4"));

                string? FormatOf(string address) {
                    Stylesheet styles = workbook.WorkbookStylesPart!.Stylesheet!;
                    CellFormat format = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)cell("Values", address).StyleIndex!.Value);
                    return styles.NumberingFormats!.Elements<NumberingFormat>().Single(item => item.NumberFormatId! == format.NumberFormatId!).FormatCode;
                }
            });
            Assert.Equal("May 2026", sheet.Cell(5, 1).GetValue<string>());
            Assert.Equal("Paid 12.5", sheet.Cell(6, 1).GetValue<string>());
            Assert.Equal("007", sheet.Cell(7, 1).GetValue<string>());
        }

        [Theory]
        [InlineData("When", "HH:mm dd/MM/yy", "hh:mm dd/mm/yy")]
        [InlineData("When", "mm", null)]
        [InlineData("When", "MM:ss", null)]
        [InlineData("When", "HH MM", null)]
        [InlineData("Amount", "N", "#,##0.0000")]
        [InlineData("Amount", "0.0.0", null)]
        [InlineData("Amount", "0.##", null)]
        [InlineData("Offset", "yyyy-MM-dd", null)]
        [InlineData("Offset", "date", null)]
        [InlineData("Wide", "N2", null)]
        [InlineData("Wide", "currency", null)]
        public void Test_ExcelTemplate_FormatWithoutTheSameMeaningInExcelStaysText(string marker, string format, string? expected) {
            var culture = (System.Globalization.CultureInfo)System.Globalization.CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.NumberDecimalDigits = 4;
            var values = new Dictionary<string, object?> {
                ["When"] = new DateTime(2026, 5, 21, 14, 37, 8),
                ["Offset"] = new DateTimeOffset(2026, 5, 21, 14, 37, 8, TimeSpan.FromHours(2)),
                ["Amount"] = 12.5m,
                ["Wide"] = 1234567890123456m
            };
            string text = format switch {
                "date" => "2026-05-21",
                "currency" => ((decimal)values["Wide"]!).ToString("C2", culture),
                _ => ((IFormattable)values[marker]!).ToString(format, culture)
            };
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Values");
            sheet.Cell(1, 1).Value("{{" + marker + ":" + format + "}}");

            sheet.ApplyTemplate(values, culture);

            if (expected == null) Assert.Equal(text, sheet.Cell(1, 1).GetValue<string>());
            InspectTemplateOutput(document, (workbook, cell) => {
                Assert.Equal(expected == null, cell("Values", "A1").DataType?.Value == CellValues.SharedString || cell("Values", "A1").DataType?.Value == CellValues.InlineString);
                Assert.Equal(expected, workbook.WorkbookStylesPart?.Stylesheet?.NumberingFormats?.Elements<NumberingFormat>().Last().FormatCode?.Value);
            });
        }

        [Theory]
        [InlineData("C2", 3, 8, "zł", "#,##0.00 \"zł\"")]
        [InlineData("C", 0, 0, "$", "\"$\"#,##0.00;(\"$\"#,##0.00)")]
        [InlineData("C0", 0, 1, "€", "\"€\"#,##0")]
        [InlineData("P0", 0, 0, "", "#,##0 %")]
        [InlineData("P1", 1, 1, "", "#,##0.0%")]
        [InlineData("P1", 2, 4, "", "%#,##0.0;%#,##0.0-")]
        [InlineData("N1", 0, 3, "", "#,##0.0;#,##0.0-")]
        [InlineData("F1", 0, 3, "", "0.0")]
        public void Test_ExcelTemplate_StandardFormatsFollowTheProvider(string format, int positive, int negative, string symbol, string expected) {
            var provider = new System.Globalization.NumberFormatInfo {
                CurrencySymbol = symbol, CurrencyPositivePattern = positive, CurrencyNegativePattern = format[0] == 'C' ? negative : 0,
                PercentPositivePattern = positive, PercentNegativePattern = format[0] == 'P' ? negative : 0,
                NumberNegativePattern = format[0] == 'N' ? negative : 1
            };
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Values");
            sheet.Cell(1, 1).Value("{{Amount:" + format + "}}");

            sheet.ApplyTemplate(new Dictionary<string, object?> { ["Amount"] = -12.5m }, provider);

            InspectTemplateOutput(document, (workbook, cell) => {
                Assert.Equal("-12.5", cell("Values", "A1").CellValue!.Text);
                Assert.Equal(expected, workbook.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.Elements<NumberingFormat>().Last().FormatCode!.Value!.Replace('\u00a0', ' ').Replace("\" zł\"", " \"zł\""));
            });
        }

        [Fact]
        public void Test_ExcelTemplate_DatesOfOtherCalendarsStayText() {
            var culture = (System.Globalization.CultureInfo)System.Globalization.CultureInfo.GetCultureInfo("th-TH").Clone();
            culture.DateTimeFormat.Calendar = new System.Globalization.ThaiBuddhistCalendar();
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Values");
            sheet.Cell(1, 1).Value("{{Date:yyyy-MM-dd}}");

            sheet.ApplyTemplate(new Dictionary<string, object?> { ["Date"] = new DateTime(2026, 5, 21) }, culture);

            Assert.Equal("2569-05-21", sheet.Cell(1, 1).GetValue<string>());
        }

        [Theory]
        [InlineData("TEXTJOIN(B2,C2,B2)", "_xlfn.TEXTJOIN(B2,C2,B2,B4)")]
        [InlineData("AGGREGATE(9.0,6,B2)", "_xlfn.AGGREGATE(9.0,6,B2,B4)")]
        [InlineData("MATCH(1,A1:A3,B2)", "MATCH(1,A1:A5,B2)")]
        [InlineData("VLOOKUP(1,A1:B3,2,B2)", "VLOOKUP(1,A1:B5,2,B2)")]
        [InlineData("XLOOKUP(1,A2,B2,C2,D2)", "_xlfn.XLOOKUP(1,A2:A4,B2:B4,C2,D2)")]
        [InlineData("HLOOKUP(1,A1:B2,2,FALSE)", "HLOOKUP(1,A1:B4,2,FALSE)")]
        [InlineData("RANK(1,B2:B3,C2)", "RANK(1,B2:B5,C2)")]
        [InlineData("NPV(C2,B2)", "NPV(C2,B2,B4)")]
        public void Test_ExcelTemplate_ArgumentsThatControlAFunctionKeepTheFirstCopy(string formula, string expected) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(4, 2).Formula(formula);

            sheet.ApplyTemplateRows(2, TemplateAmounts(1, 2), new ExcelTemplateOptions { RowsPerItem = 2 });

            InspectTemplateOutput(document, (_, cell) => Assert.Equal(expected, cell("Invoice", "B6").CellFormula!.Text));
        }

        [Fact]
        public void Test_ExcelTemplate_ChecksSharedFormulasAndRoomBelowBeforeChangingTheSheet() {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet template = AddAmountTemplate(document);
                template.Cell(6, 3).Formula("SUMPRODUCT(B1)");
                template.Cell(7, 3).Formula("SUMPRODUCT(B2)");
                template.Cell(ExcelTemplateLastRow, 1).Value("Last");
                document.Save(stream);
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
                Worksheet worksheet = GetWorksheetPartByNameForTemplateTests(package, "Invoice").Worksheet!;
                Cell Find(string address) => worksheet.Descendants<Cell>().Single(cell => cell.CellReference == address);
                Find("C6").CellFormula = new CellFormula("SUMPRODUCT(B1)") { FormulaType = CellFormulaValues.Shared, SharedIndex = 0U, Reference = "C6:C7" };
                Find("C7").CellFormula = new CellFormula { FormulaType = CellFormulaValues.Shared, SharedIndex = 0U };
                worksheet.Save();
            }
            using var loaded = ExcelDocument.Load(stream);
            ExcelSheet sheet = loaded["Invoice"];

            InvalidOperationException split = Assert.Throws<InvalidOperationException>(() =>
                sheet.ApplyTemplateRows(2, TemplateAmounts(1, 2), new ExcelTemplateOptions { RowsPerItem = 2 }));
            Assert.Contains("'B2'", split.Message);

            // The first order's extra line would still fit; both orders together do not.
            sheet.Cell(3, 1).Value("{{Lines.Product}}");
            sheet.Cell(7, 3).Formula("1");
            var lines = new[] { new TemplateOrderLine("Pen", 1), new TemplateOrderLine("Ink", 2) }.ToList();
            Assert.Throws<InvalidOperationException>(() => sheet.ApplyTemplateRows(2, new[] {
                new TemplateOrder("A", lines), new TemplateOrder("B", lines)
            }, new ExcelTemplateOptions { RowsPerItem = 2 }));

            Assert.Equal("{{Lines.Product}}", sheet.Cell(3, 1).GetValue<string>());
            Assert.Null(sheet.Cell(4, 1).GetValue<string>());
            Assert.Equal("Last", sheet.Cell(ExcelTemplateLastRow, 1).GetValue<string>());
        }

        [Theory]
        [InlineData(new[] { 2, 1, 2 }, new[] { "A2 A9", "A6" }, new[] { "B5>0", "B8>0" }, new[] { "SUM(B3:B4)>0", "SUM(B7)>0" })]
        [InlineData(new[] { 2, 2 }, new[] { "A2 A6" }, new[] { "B5>0" }, new[] { "SUM(B3:B4)>0" })]
        [InlineData(new[] { 1, 1 }, new[] { "A2 A5" }, new[] { "B4>0" }, new[] { "SUM(B3)>0" })]
        public void Test_ExcelTemplate_RulesFollowTheirOwnItem(int[] lineCounts, string[] areas, string[] formats, string[] validations) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Orders");
            sheet.Cell(2, 1).Value("{{Number}}");
            sheet.Cell(3, 1).Value("{{Lines.Product}}");
            sheet.Cell(3, 2).Value("{{Lines.Amount}}");
            sheet.Cell(4, 2).Formula("SUM(B3)");
            sheet.Range("A2:B4").ConditionalFormat().Formula("$B2>5");
            sheet.Range("A2").ConditionalFormat().Formula("B4>0");
            sheet.Range("A2").Validation().CustomFormula("SUM(B3)>0");

            sheet.ApplyTemplateRows(2, lineCounts.Select((count, index) => new TemplateOrder("Order " + index,
                Enumerable.Range(1, count).Select(line => new TemplateOrderLine("Line " + line, line)).ToList())).ToArray(),
                new ExcelTemplateOptions { RowsPerItem = 3 });

            InspectTemplateOutput(document, (workbook, _) => {
                Worksheet worksheet = workbook.WorksheetParts.Single().Worksheet!;
                ConditionalFormatting[] rules = worksheet.Elements<ConditionalFormatting>().ToArray();
                ConditionalFormatting whole = rules.Single(rule => rule.Descendants<Formula>().Single().Text == "$B2>5");
                Assert.Equal("A2:B" + (1 + lineCounts.Sum(count => count + 2)), whole.SequenceOfReferences!.InnerText);
                ConditionalFormatting[] headers = rules.Where(rule => rule != whole).ToArray();
                Assert.Equal(areas, headers.Select(rule => rule.SequenceOfReferences!.InnerText));
                Assert.Equal(formats, headers.Select(rule => rule.Descendants<Formula>().Single().Text));
                Assert.Equal(rules.Length, rules.Select(rule => rule.Elements<ConditionalFormattingRule>().Single().Priority!.Value).Distinct().Count());
                DataValidations checks = worksheet.Elements<DataValidations>().Single();
                Assert.Equal((uint)areas.Length, checks.Count!.Value);
                Assert.Equal(areas, checks.Elements<DataValidation>().Select(rule => rule.SequenceOfReferences!.InnerText));
                Assert.Equal(validations, checks.Elements<DataValidation>().Select(rule => rule.Formula1!.Text));
            });
        }

        [Theory]
        [InlineData("Parts", "'Invoice'!$A$2:$A$2,'Invoice'!$B$2:$B$2", "'Invoice'!$A$2:$A$2,'Invoice'!$A$4:$A$4,'Invoice'!$B$2:$B$2,'Invoice'!$B$4:$B$4")]
        [InlineData("_xlnm.Print_Area", "'Invoice'!$A$2:$A$2,'Invoice'!$B$2:$B$2", "'Invoice'!$A$2:$A$4,'Invoice'!$B$2:$B$4")]
        public void Test_ExcelTemplate_NamesOfSeveralRangesCoverEveryCopy(string name, string definition, string expected) {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create(new MemoryStream())) {
                AddAmountTemplate(document);
                document.Save(stream);
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
                Workbook workbook = package.WorkbookPart!.Workbook!;
                workbook.DefinedNames = new DefinedNames(new DefinedName(definition) { Name = name, LocalSheetId = 0U });
                workbook.Save();
            }
            using var loaded = ExcelDocument.Load(stream);

            loaded["Invoice"].ApplyTemplateRows(2, TemplateAmounts(1, 2), new ExcelTemplateOptions { RowsPerItem = 2 });

            InspectTemplateOutput(loaded, (workbook, _) => Assert.Equal(expected, workbook.Workbook!.DefinedNames!.Elements<DefinedName>().Single().Text));
        }

        [Fact]
        public void Test_ExcelTemplate_FormulasTakeAsManyCopiesAsExcelAccepts() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(4, 2).Formula("SUM(B2)");

            sheet.ApplyTemplateRows(2, TemplateAmounts(Enumerable.Repeat(1, 255).ToArray()), new ExcelTemplateOptions { RowsPerItem = 2 });
            document.Calculate();

            Assert.Equal(255d, sheet.Cell(512, 2).GetValue<double>());
        }

        [Theory]
        [InlineData("SUM(B3)>5", "SUM(B3,B5)>5", "SUM(B8)>5")]
        [InlineData("SUM(B3:B3)>5", "SUM(B3:B3,B5:B5)>5", "SUM(B8:B8)>5")]
        [InlineData("SUMPRODUCT(B3)>5", null, null)]
        public void Test_ExcelTemplate_RulesReadEveryEntryOfSeveralRows(string formula, string? first, string? second) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Orders");
            sheet.Cell(2, 1).Value("{{Number}}");
            sheet.Cell(3, 2).Value("{{Lines.Amount}}");
            sheet.Cell(4, 1).Value("{{Lines.Product}}");
            sheet.Range("A2").ConditionalFormat().Formula(formula);
            sheet.Range("A2").Validation().CustomFormula(formula);
            void Apply() => sheet.ApplyTemplateRows(2, new[] {
                new TemplateOrder("A", new List<TemplateOrderLine> { new TemplateOrderLine("Pen", 1), new TemplateOrderLine("Ink", 10) }),
                new TemplateOrder("B", new List<TemplateOrderLine> { new TemplateOrderLine("Pad", 5) })
            }, new ExcelTemplateOptions { RowsPerItem = 3 });

            if (first == null) Assert.Throws<InvalidOperationException>(Apply);
            else Apply();

            string[] expected = first == null ? new[] { "A2 " + formula } : new[] { "A2 " + first, "A7 " + second };
            InspectTemplateOutput(document, (workbook, _) => {
                Worksheet worksheet = workbook.WorksheetParts.Single().Worksheet!;
                Assert.Equal(expected, worksheet.Elements<ConditionalFormatting>().Select(rule => rule.SequenceOfReferences!.InnerText + " " + rule.Descendants<Formula>().Single().Text));
                Assert.Equal(expected, worksheet.Descendants<DataValidation>().Select(rule => rule.SequenceOfReferences!.InnerText + " " + rule.Formula1!.Text));
            });
            if (first == null) Assert.Equal("{{Number}}", sheet.Cell(2, 1).GetValue<string>());
        }

        [Fact]
        public void Test_ExcelTemplate_SplitRulesKeepRelativeColumns() {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet template = AddAmountTemplate(document);
                template.Cell(3, 1).Value("{{Lines.Product}}");
                template.Range("A2").ConditionalFormat().Formula("AND(B4>0,$B4>0,B$1>0)");
                document.Save(stream);
            }
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
                Worksheet worksheet = GetWorksheetPartByNameForTemplateTests(package, "Invoice").Worksheet!;
                worksheet.Elements<ConditionalFormatting>().Single().SequenceOfReferences = new DocumentFormat.OpenXml.ListValue<DocumentFormat.OpenXml.StringValue> { InnerText = "A2 C3" };
                worksheet.Save();
            }
            using var loaded = ExcelDocument.Load(stream);

            loaded["Invoice"].ApplyTemplateRows(2, new[] {
                new TemplateOrder("A", new List<TemplateOrderLine> { new TemplateOrderLine("Pen", 1), new TemplateOrderLine("Ink", 3) })
            }, new ExcelTemplateOptions { RowsPerItem = 3 });

            InspectTemplateOutput(loaded, (workbook, _) => Assert.Equal(
                new[] { "A2: AND(B5>0,$B5>0,B$1>0)", "C3:C4: AND(D5>0,$B5>0,D$1>0)" },
                workbook.WorksheetParts.Single().Worksheet!.Elements<ConditionalFormatting>()
                    .Select(rule => rule.SequenceOfReferences!.InnerText + ": " + rule.Descendants<Formula>().Single().Text)));
        }

        [Fact]
        public void Test_ExcelTemplate_RejectsFormulasThatWouldGetTooLongForOneRepeatedRow() {
            string formula = string.Join("+", Enumerable.Repeat("SUM(B2)", 1000));
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(3, 2).Formula(formula);

            Assert.Throws<InvalidOperationException>(() => sheet.ApplyTemplateRows(2, TemplateAmounts(Enumerable.Range(1, 100).ToArray())));

            Assert.Equal("{{Amount}}", sheet.Cell(2, 2).GetValue<string>());
            InspectTemplateOutput(document, (_, cell) => Assert.Equal(formula, cell("Invoice", "B3").CellFormula!.Text));
        }

        [Fact]
        public void Test_ExcelTemplate_RejectsFormulasThatWouldGetTooLongInALaterLine() {
            string formula = string.Join("+", Enumerable.Repeat("C2", 1700));
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Orders");
            sheet.Cell(2, 1).Value("{{Lines.Amount}}");
            sheet.Cell(2, 2).Formula(formula);

            Assert.Throws<InvalidOperationException>(() => sheet.ApplyTemplateRows(2, new[] {
                new TemplateOrder("A", Enumerable.Range(1, 100).Select(amount => new TemplateOrderLine("Item", amount)).ToList())
            }));

            Assert.Equal("{{Lines.Amount}}", sheet.Cell(2, 1).GetValue<string>());
        }

        [Theory]
        [InlineData("D1", 1, "SUM(B2)", 31)]
        [InlineData("A2", 2, "SUM($B$2)", 24)]
        [InlineData("A3", 2, "(SUM($B$2)+SUM(B2))", 6)]
        public void Test_ExcelTemplate_ValidationsKeepTheirOwnLengthLimit(string range, int rowsPerItem, string term, int terms) {
            string formula = string.Join("+", Enumerable.Repeat(term, terms));
            void Apply(bool validation) {
                using var document = ExcelDocument.Create(new MemoryStream());
                ExcelSheet sheet = AddAmountTemplate(document);
                if (validation) sheet.Range(range).Validation().CustomFormula(formula);
                else sheet.Range(range).ConditionalFormat().Formula(formula);
                sheet.ApplyTemplateRows(2, TemplateAmounts(Enumerable.Range(1, 10).ToArray()), new ExcelTemplateOptions { RowsPerItem = rowsPerItem });
            }

            Apply(validation: false);
            Assert.Contains("255", Assert.Throws<InvalidOperationException>(() => Apply(validation: true)).Message);
        }

        private const int ExcelTemplateLastRow = 1_048_574;

        [Fact]
        public void Test_ExcelTemplate_EmptyListLeavesOneBlankRow() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(3, 2).Formula("SUM(B2)");

            Assert.Equal(0, sheet.ApplyTemplateRows(2, TemplateAmounts()));
            document.Calculate();

            Assert.Null(sheet.Cell(2, 1).GetValue<string>());
            Assert.Equal(0d, sheet.Cell(3, 2).GetValue<double>());
        }

        private sealed record TemplateOrder(string Number, List<TemplateOrderLine> Lines);
        private sealed record TemplateOrderLine(string Product, decimal Amount);

        [Fact]
        public void Test_ExcelTemplate_RepeatsBlocksWithTheirLinesAndTotals() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Orders");
            sheet.Cell(1, 1).Value("Orders");
            sheet.Cell(2, 1).Value("Order {{Number}} with {{Lines.Count}} lines");
            sheet.Range("A2:B2").Merge();
            sheet.Cell(3, 1).Value("{{Lines.Product}}");
            sheet.Cell(3, 2).Value("{{Lines.Amount}}");
            sheet.Cell(3, 3).Formula("B3/B4");
            sheet.Cell(3, 4).Formula("SUM(B$3:B3)");
            sheet.Cell(4, 1).Value("Total {{Number}}");
            sheet.Cell(4, 2).Formula("SUBTOTAL(9,B3)");
            sheet.Cell(5, 2).Formula("SUBTOTAL(9,B2:B4)");
            sheet.Cell(6, 2).Formula("SUM(B3)");
            sheet.Cell(7, 2).Formula("B4");
            sheet.Cell(8, 2).Formula("SUMIF(A3,\"P*\",B3)");
            sheet.Cell(9, 2).Formula("AGGREGATE(9,6,B3)");
            sheet.PageSetup.PrintArea = "A1:B3";
            document.SetNamedRange("LineAmounts", "'Orders'!$B$3:$C$3", save: false);

            sheet.ApplyTemplateRows(2, new[] {
                new TemplateOrder("A", new List<TemplateOrderLine> { new TemplateOrderLine("Pen", 1), new TemplateOrderLine("Ink", 3) }),
                new TemplateOrder("B", new List<TemplateOrderLine>()),
                new TemplateOrder("C", new List<TemplateOrderLine> { new TemplateOrderLine("Pad", 5), new TemplateOrderLine("Cap", 6), new TemplateOrderLine("Clip", 7) })
            }, new ExcelTemplateOptions { RowsPerItem = 3 });
            document.Calculate();

            string?[] labels = Enumerable.Range(2, 12).Select(row => sheet.Cell(row, 1).GetValue<string>()).ToArray();
            Assert.Equal(new[] {
                "Order A with 2 lines", "Pen", "Ink", "Total A",
                "Order B with 0 lines", null, "Total B",
                "Order C with 3 lines", "Pad", "Cap", "Clip", "Total C"
            }, labels);
            Assert.Equal(new[] { 4d, 0d, 18d }, new[] { 5, 8, 13 }.Select(row => sheet.Cell(row, 2).GetValue<double>()));
            Assert.Equal(new[] { 22d, 22d, 4d }, new[] { 14, 15, 16 }.Select(row => sheet.Cell(row, 2).GetValue<double>()));
            Assert.Equal(6d, sheet.Cell(17, 2).GetValue<double>());
            Assert.Equal(6d / 18d, sheet.Cell(11, 3).GetValue<double>(), 12);
            Assert.Equal(11d, sheet.Cell(11, 4).GetValue<double>());
            InspectTemplateOutput(document, (workbook, cell) => {
                Assert.Equal("SUBTOTAL(9,B10:B12)", cell("Orders", "B13").CellFormula!.Text);
                Assert.Equal("SUM(B3:B4,B7,B10:B12)", cell("Orders", "B15").CellFormula!.Text);
                Assert.Equal("SUMIF(A3:A12,\"P*\",B3:B12)", cell("Orders", "B17").CellFormula!.Text);
                Assert.Equal("_xlfn.AGGREGATE(9,6,B3:B4,B7,B10:B12)", cell("Orders", "B18").CellFormula!.Text);
                Assert.EndsWith("$A$1:$B$12", workbook.Workbook!.DefinedNames!.Elements<DefinedName>().Single(name => name.Name == "_xlnm.Print_Area").Text);
                Assert.Equal("'Orders'!$B$3:$C$4,'Orders'!$B$7:$C$7,'Orders'!$B$10:$C$12",
                    workbook.Workbook!.DefinedNames!.Elements<DefinedName>().Single(name => name.Name == "LineAmounts").Text);
                Assert.Equal(new[] { "A2:B2", "A6:B6", "A9:B9" },
                    workbook.WorksheetParts.Single().Worksheet!.Descendants<MergeCell>().Select(merge => merge.Reference!.Value!));
            });
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatsListsOfDictionariesAndReportsMissingLists() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(2, 2).Value("{{Lines.Count}}");
            sheet.Cell(3, 1).Value("{{Lines.Product}}");
            sheet.SetExactRowHeight(3, OfficeIMO.OfficeLength.Points(31));
            var options = new ExcelTemplateOptions { RowsPerItem = 2 };
            Dictionary<string, object?> Line(string product) => new() { ["Product"] = product };
            int reads = 0;
            IEnumerable<object> ReadLines() {
                reads++;
                yield return Line("Pen");
                yield return Line("Ink");
            }

            int replacements = sheet.ApplyTemplateRows(2, new IDictionary<string, object?>[] {
                new Dictionary<string, object?> { ["Name"] = "A", ["Lines"] = ReadLines() },
                new Dictionary<string, object?> { ["Name"] = "B", ["Lines"] = Array.Empty<object>() },
                new Dictionary<string, object?> { ["Name"] = "C" }
            }, options);

            Assert.Equal(new string?[] { "A", "Pen", "Ink", "B", null, "C", "{{Lines.Product}}" },
                Enumerable.Range(2, 7).Select(row => sheet.Cell(row, 1).GetValue<string>()));
            Assert.Equal(new[] { 2d, 0d }, new[] { 2, 5 }.Select(row => sheet.Cell(row, 2).GetValue<double>()));
            Assert.Equal(7, replacements);
            Assert.Equal(1, reads);
            InspectTemplateOutput(document, (workbook, _) => Assert.Equal(new uint[] { 3, 4, 6, 8 },
                workbook.WorksheetParts.Single().Worksheet!.Descendants<Row>().Where(row => row.Height?.Value == 31).Select(row => row.RowIndex!.Value)));

            sheet.Cell(10, 1).Value("{{Lines.Product}} {{Notes.Text}}");
            InvalidOperationException error = Assert.Throws<InvalidOperationException>(() => sheet.ApplyTemplateRows(10, new[] {
                new Dictionary<string, object?> { ["Lines"] = new[] { Line("Pen") }, ["Notes"] = new[] { Line("x") } }
            }));
            Assert.Contains("'Lines'", error.Message);
            Assert.Contains("'Notes'", error.Message);
        }

        [Theory]
        [InlineData("SUM(B2)", 300)]
        [InlineData("SUBTOTAL(9,B2)", 255)]
        [InlineData("SUM(B2,C2)", 128)]
        [InlineData("SUBTOTAL(9,B2,C2)+1", 128)]
        [InlineData("SUMPRODUCT(B2,C2)", 2)]
        [InlineData("SUM(B2:B2*C2:C2)", 2)]
        [InlineData("_xlfn.AGGREGATE(14,6,B2,1)", 2)]
        [InlineData("B2*2", 2, true)]
        public void Test_ExcelTemplate_RejectsFormulasThatCannotCoverTheBlocksBeforeChangingTheSheet(string formula, int items, bool withChart = false) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = AddAmountTemplate(document);
            sheet.Cell(4, 2).Formula(formula);
            if (withChart) sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions { Row = 6, Column = 4, HasHeaders = true });

            Assert.Throws<InvalidOperationException>(() => sheet.ApplyTemplateRows(2,
                TemplateAmounts(Enumerable.Range(1, items).ToArray()), new ExcelTemplateOptions { RowsPerItem = 2 }));

            Assert.Equal("{{Amount}}", sheet.Cell(2, 2).GetValue<string>());
            InspectTemplateOutput(document, (_, cell) => Assert.Equal(formula, cell("Invoice", "B4").CellFormula!.Text));
        }
    }
}
