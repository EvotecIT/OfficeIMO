using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using Xunit;
using OfficeColor = global::OfficeIMO.OfficeColor;
using OfficeLength = global::OfficeIMO.OfficeLength;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_CellProtection_UnlockedInputsAndHiddenFormulasSurviveSaveOnProtectedSheet() {
            string filePath = Path.Combine(_directoryWithFiles, "CellProtection.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Quote");
                sheet.Cell(1, 2).Value(10).Locked(false);
                sheet.Range("B3:C4").Locked(false);
                sheet.Cell(2, 2).Formula("=B1*125").FormulaHidden();
                sheet.Cell(5, 2).Value(1).Locked(false).Locked();
                document.DefineNamedStyle("Input", new ExcelStyleDefinition { Locked = false, FormulaHidden = true });
                sheet.ApplyNamedStyle("Input", "D1:D1");
                sheet.Protect();
                document.Save();
            }

            using (var reopened = ExcelDocument.Load(filePath)) {
                ExcelSheet sheet = reopened["Quote"];
                Assert.False(sheet.Cell(1, 2).GetStyle().Locked);
                Assert.False(sheet.Cell(4, 3).GetStyle().Locked);
                ExcelCellStyleInfo formula = sheet.Cell(2, 2).GetStyle();
                Assert.True(formula.Locked);
                Assert.True(formula.FormulaHidden);
                ExcelCellStyleInfo named = sheet.Cell(1, 4).GetStyle();
                Assert.False(named.Locked);
                Assert.True(named.FormulaHidden);
                // Locking a cell again restores Excel's default, so it shares the untouched cells' style.
                Assert.True(sheet.Cell(5, 2).GetStyle().Locked);
                Assert.Equal(0U, sheet.Cell(5, 2).GetStyle().StyleIndex);
            }

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false);
            Stylesheet styles = spreadsheet.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(styles));
            Cell input = spreadsheet.WorkbookPart.WorksheetParts.Single().Worksheet!.Descendants<Cell>().Single(cell => cell.CellReference == "B1");
            CellFormat inputFormat = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)input.StyleIndex!.Value);
            Assert.True(inputFormat.ApplyProtection!.Value);
            Assert.False(inputFormat.Protection!.Locked!.Value);
        }

        [Fact]
        public void Test_CellStyles_IndentAndPatternFillsOnCellsAndRanges() {
            string filePath = Path.Combine(_directoryWithFiles, "IndentPatternFill.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Child").Indent(2);
                sheet.Cell(2, 1).Value("Right").HorizontalAlignment(ExcelHorizontalAlignment.Right).Indent(1);
                sheet.Cell(3, 1).FillColor(OfficeColor.Yellow, ExcelPatternType.DarkGrid, OfficeColor.Blue);
                sheet.Range("B1:C2").FillColor(OfficeColor.White, ExcelPatternType.LightTrellis).Indent(3);
                sheet.Range("D1:D2").FillColor(OfficeColor.Red);
                document.Save();
            }

            using var reopened = ExcelDocument.Load(filePath);
            ExcelSheet data = reopened["Data"];
            ExcelCellStyleInfo child = data.Cell(1, 1).GetStyle();
            Assert.Equal(2U, child.Indent);
            Assert.Equal("left", child.HorizontalAlignmentToken);
            Assert.Equal("right", data.Cell(2, 1).GetStyle().HorizontalAlignmentToken);
            ExcelCellStyleInfo grid = data.Cell(3, 1).GetStyle();
            Assert.Equal("darkGrid", grid.FillPatternToken);
            Assert.Equal("FF0000FF", grid.FillPatternForegroundColorArgb);
            Assert.Equal("FFFFFF00", grid.FillPatternBackgroundColorArgb);
            ExcelCellStyleInfo trellis = data.Cell(2, 3).GetStyle();
            Assert.Equal("lightTrellis", trellis.FillPatternToken);
            Assert.Null(trellis.FillPatternForegroundColorArgb);
            Assert.Equal(3U, trellis.Indent);
            Assert.Equal(data.Cell(1, 2).GetStyle().StyleIndex, trellis.StyleIndex);
            Assert.Equal("solid", data.Cell(2, 4).GetStyle().FillPatternToken);
            Assert.Throws<ArgumentOutOfRangeException>(() => data.Cell(5, 1).FillColor(OfficeColor.Red, ExcelPatternType.None));
            Assert.Throws<ArgumentOutOfRangeException>(() => data.Cell(5, 1).Indent(251));
        }

        [Fact]
        public void Test_StyleDefinition_PatternFillBordersIndentAndProtectionShareStyleEntries() {
            var definition = new ExcelStyleDefinition {
                BackgroundColor = OfficeColor.White, FillPattern = ExcelPatternType.Gray125, PatternColor = OfficeColor.Gray,
                TopBorder = new ExcelBorderLine(ExcelBorderStyle.Thick, OfficeColor.Blue),
                BottomBorder = new ExcelBorderLine(ExcelBorderStyle.Double),
                DiagonalBorder = new ExcelBorderLine(ExcelBorderStyle.Thin, OfficeColor.Red), DiagonalDown = true,
                Indent = 1, Locked = false, FormulaHidden = true
            };
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            document.DefineNamedStyle("Entry", definition);
            document.DefineNamedStyle("Entry Copy", definition);
            sheet.ApplyNamedStyle("Entry", "A1:A1");
            sheet.ApplyNamedStyle("Entry Copy", "B1:B1");
            using var output = new MemoryStream();
            document.Save(output);

            output.Position = 0;
            using var reopened = ExcelDocument.Load(output);
            ExcelCellStyleInfo style = reopened["Data"].Cell(1, 1).GetStyle();
            Assert.Equal("gray125", style.FillPatternToken);
            Assert.Equal("thick", style.Border!.Top!.Style);
            Assert.Equal("FF0000FF", style.Border.Top.ColorArgb);
            Assert.Equal("double", style.Border.Bottom!.Style);
            Assert.Null(style.Border.Left);
            Assert.True(style.Border.DiagonalDown);
            Assert.False(style.Border.DiagonalUp);
            Assert.Equal("thin", style.Border.Diagonal!.Style);
            Assert.Equal(1U, style.Indent);
            Assert.Equal("left", style.HorizontalAlignmentToken);
            Assert.False(style.Locked);
            Assert.True(style.FormulaHidden);

            Stylesheet styles = reopened.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            CellFormat[] named = styles.CellStyleFormats!.Elements<CellFormat>().Skip(1).ToArray();
            Assert.Equal(2, named.Length);
            Assert.Equal(named[0].BorderId!.Value, named[1].BorderId!.Value);
            Assert.Equal(named[0].FillId!.Value, named[1].FillId!.Value);
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(styles));
            Assert.Throws<ArgumentException>(() => document.DefineNamedStyle("Broken",
                new ExcelStyleDefinition { DiagonalBorder = new ExcelBorderLine(ExcelBorderStyle.Thin) }));
        }

        [Fact]
        public void Test_CellProtectionAndSplit_ReadFromExcelSavedWorkbook() {
            // Excel for Mac opened OfficeIMO's output, confirmed each setting and saved it again (see the provenance file).
            string source = Path.Combine(_directoryDocuments, "ExcelPreservationCorpus", "excel-protection-split.xlsx");
            using var document = ExcelDocument.Load(source);
            ExcelSheet protect = document["Protect"];
            Assert.False(protect.Cell(1, 2).GetStyle().Locked);
            Assert.True(protect.Cell(1, 1).GetStyle().Locked);
            Assert.True(protect.Cell(2, 2).GetStyle().FormulaHidden);
            Assert.Equal(2U, protect.Cell(3, 1).GetStyle().Indent);
            Assert.Equal("darkGrid", protect.Cell(4, 1).GetStyle().FillPatternToken);

            ExcelWorksheetViewInfo split = document["Split"].View.Inspect();
            Assert.Equal(2400D, split.HorizontalSplit);
            Assert.Equal(1200D, split.VerticalSplit);
            Assert.Equal("D8", split.TopLeftCell);
            Assert.Equal("bottomRight", split.ActivePane);
        }

        [Fact]
        public void Test_SplitPanes_AuthorReadAndRemove() {
            string filePath = Path.Combine(_directoryWithFiles, "SplitPanes.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Both").View.Split(OfficeLength.Points(120), OfficeLength.Points(60), "D8");
                document.AddSheet("Columns").View.Split(leftPaneWidth: OfficeLength.Points(90));
                ExcelSheetView removed = document.AddSheet("Removed").View;
                removed.Freeze(2, 1);
                removed.Split(OfficeLength.Points(90)).Split();
                Assert.Throws<ArgumentException>(() => document.AddSheet("Invalid").View.Split(
                    OfficeLength.Points(90), activePane: ExcelPane.BottomLeft));
                document.Save();
            }

            using (var reopened = ExcelDocument.Load(filePath)) {
                ExcelWorksheetViewInfo both = reopened["Both"].View.Inspect();
                Assert.Null(both.PaneState);
                Assert.Equal(2400D, both.HorizontalSplit);
                Assert.Equal(1200D, both.VerticalSplit);
                Assert.Equal("D8", both.TopLeftCell);
                Assert.Equal("bottomRight", both.ActivePane);
                Assert.Equal(0, reopened["Both"].View.FrozenRows);

                ExcelWorksheetViewInfo columns = reopened["Columns"].View.Inspect();
                Assert.Equal(1800D, columns.HorizontalSplit);
                Assert.Null(columns.VerticalSplit);
                Assert.Equal("topRight", columns.ActivePane);

                Assert.False(reopened["Removed"].View.Inspect().HasPane);
            }

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false);
            var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
            foreach (WorksheetPart worksheet in spreadsheet.WorkbookPart!.WorksheetParts) {
                Assert.Empty(validator.Validate(worksheet.Worksheet!));
            }
        }
    }
}
