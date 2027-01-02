using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using System.Globalization;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Tests for various data validation types.
    /// </summary>
    public partial class Excel {
        [Theory]
        [InlineData("$B:$B", "B1048576")]
        [InlineData("5:5", "XFD5")]
        [InlineData("XFD:XFD", "XFD2")]
        [InlineData("1048576:1048576", "C1048576")]
        public void WholeGridValidationRangesSupportQueryMessageUpdateAndPartialRemoval(string range, string cell) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Range(range).Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 10, errorTitle: "Existing error", errorMessage: "Use 1-10");

            Assert.Single(sheet.GetDataValidations(cell));
            sheet.UpdateDataValidations(range, message => message.Prompt = "Choose a value");
            var validation = Assert.Single(sheet.GetDataValidations(cell));
            Assert.Equal("Choose a value", validation.Prompt);
            Assert.Equal("Existing error", validation.ErrorTitle);
            Assert.False(validation.ShowInputMessage);

            sheet.RemoveDataValidations(cell);
            Assert.Empty(sheet.GetDataValidations(cell));
            Assert.NotEmpty(sheet.GetDataValidations());
            Assert.Throws<ArgumentException>(() => sheet.GetDataValidations("XFE:XFE"));
            Assert.Throws<ArgumentException>(() => sheet.GetDataValidations("1048577:1048577"));
        }

        [Fact]
        public void ValidationWritesOnlySuppliedMessagesInWorksheetOrder() {
            using ExcelDocument original = ExcelDocument.Create();
            original.AddSheet("Data");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet.Append(
                    new MergeCells(new MergeCell { Reference = "C1:D1" }), new PageMargins()));
            ExcelSheet sheet = document.Sheets.Single();
            sheet.Range("A1").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 10, errorMessage: "Use 1-10");

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                DataValidations validations = Assert.Single(snapshot.Worksheet("Data").Worksheet.Elements<DataValidations>());
                Assert.IsType<MergeCells>(validations.PreviousSibling());
                Assert.IsType<PageMargins>(validations.NextSibling());
            }
            Assert.Null(Assert.Single(sheet.GetDataValidations()).ErrorTitle);

            sheet.UpdateDataValidations("A1", message => message.Prompt = "Choose a value");
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                DataValidation validation = Assert.Single(snapshot.Worksheet("Data").Worksheet.Elements<DataValidations>().Single().Elements<DataValidation>());
                Assert.Null(validation.PromptTitle);
                Assert.Equal("Choose a value", validation.Prompt!.Value);
            }
            sheet.UpdateDataValidations("A1", message => {
                message.Prompt = null;
                message.PromptTitle = string.Empty;
            });
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                DataValidation validation = Assert.Single(snapshot.Worksheet("Data").Worksheet.Elements<DataValidations>().Single().Elements<DataValidation>());
                Assert.Null(validation.Prompt);
                Assert.Equal(string.Empty, validation.PromptTitle!.Value);
                Assert.Equal("Use 1-10", validation.Error!.Value);
            }
        }

        [Fact]
        public void ValidationWholeNumberBetween() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationWholeNumber.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Range("A1:A10").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 10, errorTitle: "Error", errorMessage: "1-10");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                DataValidation dv = wsPart.Worksheet.Descendants<DataValidation>().First();
                Assert.Equal(DataValidationValues.Whole, dv.Type!.Value);
                Assert.Equal(DataValidationOperatorValues.Between, dv.Operator!.Value);
                Assert.Equal("1", dv.GetFirstChild<Formula1>()!.Text);
                Assert.Equal("10", dv.GetFirstChild<Formula2>()!.Text);
                Assert.Equal("Error", dv.ErrorTitle!.Value);
                Assert.Equal("1-10", dv.Error!.Value);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void ValidationRangeFluentListAndMessages() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationRangeFluentList.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Range("B2:B5").Validation().List("Open", "Closed", "Pending");
                sheet.SetDataValidationMessages("B2:B5", new ExcelDataValidationMessageOptions {
                    PromptTitle = "Status",
                    Prompt = "Pick a status",
                    ErrorTitle = "Invalid status",
                    Error = "Use the list"
                });
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                DataValidation dv = wsPart.Worksheet.Descendants<DataValidation>().First();
                Assert.Equal(DataValidationValues.List, dv.Type!.Value);
                Assert.Equal("B2:B5", dv.SequenceOfReferences!.InnerText);
                Assert.Equal("\"Open,Closed,Pending\"", dv.GetFirstChild<Formula1>()!.Text);
                Assert.Equal("Status", dv.PromptTitle!.Value);
                Assert.Equal("Invalid status", dv.ErrorTitle!.Value);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void ValidationDecimalGreaterThan() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationDecimal.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Range("B1:B10").Validation().Decimal(ExcelDataValidationOperator.GreaterThan, 5.5);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                DataValidation dv = wsPart.Worksheet.Descendants<DataValidation>().First();
                Assert.Equal(DataValidationValues.Decimal, dv.Type!.Value);
                Assert.Equal(DataValidationOperatorValues.GreaterThan, dv.Operator!.Value);
                Assert.Equal("5.5", dv.GetFirstChild<Formula1>()!.Text);
                Assert.Null(dv.GetFirstChild<Formula2>());
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void ValidationDateLessThanOrEqual() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationDate.xlsx");
            DateTime dt = new DateTime(2024, 1, 1);
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Range("C1:C10").Validation().Date(ExcelDataValidationOperator.LessThanOrEqual, dt);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                DataValidation dv = wsPart.Worksheet.Descendants<DataValidation>().First();
                Assert.Equal(DataValidationValues.Date, dv.Type!.Value);
                Assert.Equal(DataValidationOperatorValues.LessThanOrEqual, dv.Operator!.Value);
                string expected = dt.ToOADate().ToString(CultureInfo.InvariantCulture);
                Assert.Equal(expected, dv.GetFirstChild<Formula1>()!.Text);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void ValidationTimeEqual() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationTime.xlsx");
            TimeSpan ts = TimeSpan.FromHours(12);
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Range("D1:D10").Validation().Time(ExcelDataValidationOperator.Equal, ts);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                DataValidation dv = wsPart.Worksheet.Descendants<DataValidation>().First();
                Assert.Equal(DataValidationValues.Time, dv.Type!.Value);
                Assert.Equal(DataValidationOperatorValues.Equal, dv.Operator!.Value);
                string expected = ts.TotalDays.ToString(CultureInfo.InvariantCulture);
                Assert.Equal(expected, dv.GetFirstChild<Formula1>()!.Text);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void ValidationTextLengthLessThan() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationTextLength.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Range("E1:E10").Validation().TextLength(ExcelDataValidationOperator.LessThan, 10);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                DataValidation dv = wsPart.Worksheet.Descendants<DataValidation>().First();
                Assert.Equal(DataValidationValues.TextLength, dv.Type!.Value);
                Assert.Equal(DataValidationOperatorValues.LessThan, dv.Operator!.Value);
                Assert.Equal("10", dv.GetFirstChild<Formula1>()!.Text);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void ValidationCustomFormula() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationCustom.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Range("F1:F10").Validation().CustomFormula("SUM(A1:B1)>10");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                DataValidation dv = wsPart.Worksheet.Descendants<DataValidation>().First();
                Assert.Equal(DataValidationValues.Custom, dv.Type!.Value);
                Assert.Null(dv.Operator);
                Assert.Equal("SUM(A1:B1)>10", dv.GetFirstChild<Formula1>()!.Text);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void ValidationListNamedRange() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationListNamedRange.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet options = document.AddSheet("Options");
                ExcelSheet data = document.AddSheet("Data");

                options.Cell(1, 1).Value("Open");
                options.Cell(2, 1).Value("Closed");
                options.Cell(3, 1).Value("Pending");
                document.SetNamedRange("StatusOptions", "'Options'!A1:A3", save: false);
                data.Range("B2:B5").Validation().ListNamedRange("StatusOptions");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = GetWorksheetPartByName(spreadsheet, "Data");
                DataValidation dv = wsPart.Worksheet.Descendants<DataValidation>().First();
                Assert.Equal(DataValidationValues.List, dv.Type!.Value);
                Assert.Equal("=StatusOptions", dv.GetFirstChild<Formula1>()!.Text);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void ValidationListRange() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationListRange.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet options = document.AddSheet("Options");
                ExcelSheet data = document.AddSheet("Data");

                options.Cell(1, 1).Value("Open");
                options.Cell(2, 1).Value("Closed");
                options.Cell(3, 1).Value("Pending");
                data.Range("B2:B5").Validation().ListRange("A1:A3", "Options");
                document.Save();
            }

            // Excel keeps validation lists that refer to another sheet in the Office 2010 extension.
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365).Validate(spreadsheet));
                WorksheetPart wsPart = GetWorksheetPartByName(spreadsheet, "Data");
                Assert.Empty(wsPart.Worksheet.Descendants<DataValidation>());
                var dv = Assert.Single(wsPart.Worksheet.Descendants<DocumentFormat.OpenXml.Office2010.Excel.DataValidation>());
                Assert.Equal(DataValidationValues.List, dv.Type!.Value);
                Assert.Equal("'Options'!$A$1:$A$3", dv.DataValidationForumla1!.Formula!.Text);
                Assert.Equal("B2:B5", dv.ReferenceSequence!.Text);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                ExcelSheet data = document["Data"];
                ExcelDataValidation rule = Assert.Single(data.GetDataValidations("B3"));
                Assert.Equal(ExcelDataValidationType.List, rule.Type);
                Assert.Equal("'Options'!$A$1:$A$3", rule.Formula1);
                data.RemoveDataValidations("B2:B5");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Worksheet worksheet = GetWorksheetPartByName(spreadsheet, "Data").Worksheet;
                Assert.Empty(worksheet.Descendants<DocumentFormat.OpenXml.Office2010.Excel.DataValidation>());
                Assert.Null(worksheet.GetFirstChild<WorksheetExtensionList>());
            }
        }

        [Fact]
        public void UpdateDataValidationsChangesCriteriaInPlaceAndMovesCrossSheetRules() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationUpdateCriteria.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Lists").Cell(1, 1).Value("Open");
                ExcelSheet data = document.AddSheet("Data");
                data.Range("B2:B5").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 5, errorTitle: "Too small", errorMessage: "Enter more");
                data.UpdateDataValidations("B2:B5", rule => {
                    rule.PromptTitle = "Amount";
                    rule.Prompt = "Type an amount";
                });
                data.UpdateDataValidations("B2:B5", rule => {
                    rule.Type = ExcelDataValidationType.Decimal;
                    rule.Operator = ExcelDataValidationOperator.Between;
                    rule.Formula1 = "1.5";
                    rule.Formula2 = "9.5";
                    rule.AllowBlank = false;
                });
                data.Range("C2:C5").Validation().List("a", "b");
                data.UpdateDataValidations("C2:C5", rule => {
                    rule.Formula1 = "Lists!$A$1:$A$3";
                    rule.SuppressDropDown = true;
                });
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                ExcelSheet data = document["Data"];
                ExcelDataValidation amount = Assert.Single(data.GetDataValidations("B2"));
                Assert.Equal(("B2:B5", ExcelDataValidationType.Decimal, (ExcelDataValidationOperator?)ExcelDataValidationOperator.Between, "1.5", "9.5", false), (amount.Range, amount.Type, amount.Operator, amount.Formula1, amount.Formula2, amount.AllowBlank));
                Assert.Equal(("Too small", "Enter more", "Amount", "Type an amount"), (amount.ErrorTitle, amount.Error, amount.PromptTitle, amount.Prompt));
                ExcelDataValidation list = Assert.Single(data.GetDataValidations("C2"));
                Assert.Equal(("C2:C5", ExcelDataValidationType.List, "Lists!$A$1:$A$3", true), (list.Range, list.Type, list.Formula1, list.SuppressDropDown));

                // Back to a same-sheet source: the rule returns to the standard collection.
                data.UpdateDataValidations("C2:C5", rule => rule.Formula1 = "$H$1:$H$3");
                Assert.Throws<ArgumentException>(() => data.UpdateDataValidations("B2:B5", rule => rule.Formula2 = null));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365).Validate(spreadsheet));
                Worksheet worksheet = GetWorksheetPartByName(spreadsheet, "Data").Worksheet;
                Assert.Empty(worksheet.Descendants<DocumentFormat.OpenXml.Office2010.Excel.DataValidation>());
                Assert.Equal(new[] { "B2:B5", "C2:C5" }, worksheet.Descendants<DataValidation>().Select(rule => rule.SequenceOfReferences!.InnerText));
                Assert.Equal("$H$1:$H$3", worksheet.Descendants<DataValidation>().Last().GetFirstChild<Formula1>()!.Text);
            }
        }

        [Fact]
        public void ExcelMadeCrossSheetValidationIsReadAndEditedInItsExtension() {
            string source = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelFormulaCorpus", "data-validation-cross-sheet-native.xlsx");
            string filePath = Path.Combine(_directoryWithFiles, "ValidationExcelCrossSheet.xlsx");
            File.Copy(source, filePath, overwrite: true);
            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelSheet data = document["Data"];
                ExcelDataValidation list = Assert.Single(data.GetDataValidations("A2"));
                Assert.Equal(("A1:A5", ExcelDataValidationType.List, "Lists!$A$1:$A$3"), (list.Range, list.Type, list.Formula1));
                ExcelDataValidation whole = Assert.Single(data.GetDataValidations("B2"));
                // Excel leaves out the default between operator.
                Assert.Equal((ExcelDataValidationType.Whole, (ExcelDataValidationOperator?)null, "1", "10"), (whole.Type, whole.Operator, whole.Formula1, whole.Formula2));
                data.UpdateDataValidations("A1:A5", rule => rule.Formula1 = "Lists!$A$1:$A$2");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Worksheet worksheet = GetWorksheetPartByName(spreadsheet, "Data").Worksheet;
                var rule = Assert.Single(worksheet.Descendants<DocumentFormat.OpenXml.Office2010.Excel.DataValidation>());
                Assert.Equal("Lists!$A$1:$A$2", rule.DataValidationForumla1!.Formula!.Text);
                Assert.Equal("A1:A5", rule.ReferenceSequence!.Text);
                Assert.Single(worksheet.Descendants<DataValidation>());
            }
        }

        [Fact]
        public void ValidationListRangeOnCurrentSheet() {
            string filePath = Path.Combine(_directoryWithFiles, "ValidationListRangeOnCurrentSheet.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet data = document.AddSheet("Data");

                data.Cell(1, 4).Value("Open");
                data.Cell(2, 4).Value("Closed");
                data.Cell(3, 4).Value("Pending");
                data.Range("B2:B5").Validation().ListRange("D1:D3");
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                DataValidation dv = wsPart.Worksheet.Descendants<DataValidation>().First();
                Assert.Equal(DataValidationValues.List, dv.Type!.Value);
                Assert.Equal("=$D$1:$D$3", dv.GetFirstChild<Formula1>()!.Text);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Theory]
        [InlineData("A1:A3", "$A$1:$A$3")]
        [InlineData("A:A", "$A:$A")]
        [InlineData("2:2", "$2:$2")]
        [InlineData("'US$ rates'!B2", "'US$ rates'!$B$2")]
        [InlineData("$A1:$A3", "$A1:$A3")]
        [InlineData("=A1:A3", "A1:A3")]
        [InlineData("OFFSET(A1,0,0,3)", "OFFSET(A1,0,0,3)")]
        public void EveryCellOfAListRuleOffersTheSamePlainRange(string source, string stored) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Range("D1:D20").Validation().ListRange(source);

            Assert.Equal(stored, Assert.Single(sheet.GetDataValidations()).Formula1!.TrimStart('='));
        }

        [Fact]
        public void ValidationListRefusesSeveralRanges() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelRange target = document.AddSheet("Data (East)").Range("B2:B5");
            document.SetNamedRange("Options", "'Data (East)'!D1:D3,'Data (East)'!F1:F3", save: false);

            Assert.Throws<ArgumentException>(() => target.Validation().ListRange("D1:D3,F1:F3"));
            Assert.Throws<ArgumentException>(() => target.Validation().ListRange("D1:D3,F1:F3", "Data (East)"));
            Assert.Throws<ArgumentException>(() => target.Validation().ListRange("'Data (East)'!D1:D3,'Data (East)'!F1:F3"));
            Assert.Throws<ArgumentException>(() => target.Validation().ListNamedRange("Options"));
            Assert.Throws<ArgumentException>(() => target.Validation().ListRange("D1:D3,Options"));
            target.Validation().ListRange("'North, south'!D1:D3");
            // Brackets of a table reference hold column names, which may contain anything.
            Assert.Throws<ArgumentException>(() => target.Validation().ListRange("Table1[Status)],A1:A3"));
            Assert.Throws<ArgumentException>(() => target.Validation().ListRange("Table1[Owner''s '[old']],A1:A3"));
            target.Validation().ListRange("OFFSET(D1,0,0,3,1)");
            target.Validation().ListRange("INDEX(Table1[[Status)]],0)");
        }

        [Fact]
        public void ValidationFormulaLimitsAreEnforcedBeforeInvalidOpenXmlIsWritten() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");

            sheet.Range("A1").Validation().List(new[] { new string('x', 255) });

            Assert.Throws<ArgumentException>(() =>
                sheet.Range("A3").Validation().List(new[] { "one,two" }));
            Assert.Throws<ArgumentException>(() =>
                sheet.Range("A4").Validation().CustomFormula(new string('x', ExcelSheet.MaxDataValidationFormulaLength + 1)));

            using var saved = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal("\"" + new string('x', 255) + "\"", Assert.Single(saved.Sheets[0].GetDataValidations()).Formula1);
        }
    }
}
