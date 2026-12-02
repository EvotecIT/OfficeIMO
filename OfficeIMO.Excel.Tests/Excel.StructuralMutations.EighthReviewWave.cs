using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;
using Xnsv = DocumentFormat.OpenXml.Office2021.Excel.NamedSheetViews;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(ExcelCellShiftDirection.Right, true)]
        [InlineData(ExcelCellShiftDirection.Down, true)]
        [InlineData(ExcelCellShiftDirection.Left, false)]
        [InlineData(ExcelCellShiftDirection.Up, false)]
        public void Test_CellShift_RejectsPartiallyIntersectingCrossSheetReferences(
            ExcelCellShiftDirection direction,
            bool inserting) {
            using var document = ExcelDocument.Create();
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet summary = document.AddSheet("Summary");
            data.Cell(1, 1).SetValue(1);
            data.Cell(1, 2).SetValue(2);
            data.Cell(2, 1).SetValue(3);
            data.Cell(2, 2).SetValue(4);
            summary.Cell(1, 1).SetFormula("SUM(Data!A1:B2)");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => {
                if (inserting) data.PlanInsertCells("A1", direction);
                else data.PlanDeleteCells("A1", direction);
            });

            Assert.Contains("partially overlapping", exception.Message);
            Assert.Equal("SUM(Data!A1:B2)", Assert.Single(summary.GetFormulaCells()).Formula);
        }

        [Theory]
        [InlineData(ExcelCellShiftDirection.Down, "A5", "A1", "A6")]
        [InlineData(ExcelCellShiftDirection.Right, "E1", "A1", "F1")]
        public void Test_CellShift_RemapsAndProtectsCellBackedConnectionParameters(
            ExcelCellShiftDirection direction,
            string parameterCell,
            string insertionCell,
            string shiftedCell) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            AddRawCellBackedConnection(document, sheet, parameterCell);

            sheet.InsertCells(insertionCell, direction);
            Assert.Equal(shiftedCell, SavedConnectionParameterCell(document));

            ExcelCellShiftDirection deletionDirection = direction == ExcelCellShiftDirection.Down
                ? ExcelCellShiftDirection.Up
                : ExcelCellShiftDirection.Left;
            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.PlanDeleteCells(shiftedCell, deletionDirection));
            Assert.Contains("connection parameter", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(shiftedCell, SavedConnectionParameterCell(document));
        }

        [Fact]
        public void Test_RangeMutations_RemapAndRemoveLegacyCommentVml() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.SetComment(1, 1, "Move me", author: "Tester");
            int[] before = SavedCommentVmlAnchor(sheet);

            sheet.Range("A1").MoveTo("B1");

            Assert.False(sheet.HasComment(1, 1));
            Assert.True(sheet.HasComment(1, 2));
            int[] after = SavedCommentVmlAnchor(sheet);
            Assert.Equal(before[0] + 1, after[0]);
            Assert.Equal(before[4] + 1, after[4]);

            sheet.DeleteCells("B1", ExcelCellShiftDirection.Left);

            WorksheetPart saved = sheet.SdkWorksheetPart();
            Assert.Null(saved.WorksheetCommentsPart);
            Assert.Empty(saved.VmlDrawingParts);
        }

        [Fact]
        public void Test_StructuralMutations_RemapInternalHyperlinkTargets() {
            using var document = ExcelDocument.Create();
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet summary = document.AddSheet("Summary");
            data.Cell(2, 2).SetValue("Target");
            var hyperlinks = ExcelSheet.InsertWorksheetElement(summary.WorksheetMetadataRoot, "hyperlinks");
            var hyperlink = hyperlinks.Append(hyperlinks.CreateElement(hyperlinks.NamespaceId, "hyperlink"));
            hyperlink.SetAttribute("ref", "D1");
            hyperlink.SetAttribute("location", "Data!B2");

            data.InsertColumnsTransactional(2);
            Assert.Equal("Data!C2", SavedHyperlinkLocation(summary));

            data.InsertCells("C2", ExcelCellShiftDirection.Down);
            Assert.Equal("Data!C3", SavedHyperlinkLocation(summary));

            data.Range("C3").MoveTo("E5");
            Assert.Equal("Data!E5", SavedHyperlinkLocation(summary));
        }

        [Fact]
        public void Test_StructuralMutations_RemapNamedSheetViewFilterRanges() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            SetRawNamedSheetViewFilter(sheet, "A1:C10");

            sheet.DeleteColumnsTransactional(3);
            Assert.Equal("A1:B10", SavedNamedSheetViewFilterRange(sheet));

            SetRawNamedSheetViewFilter(sheet, "A1:A10");
            sheet.InsertCells("A1", ExcelCellShiftDirection.Down);
            Assert.Equal("A2:A11", SavedNamedSheetViewFilterRange(sheet));

            sheet.Range("A2:A11").MoveTo("C2");
            Assert.Equal("C2:C11", SavedNamedSheetViewFilterRange(sheet));
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Test_FormulaInspection_HonorsPackageRecalculationFlags(bool workbookLevel) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue(1);
            sheet.Cell(1, 2).SetFormula("A1*2");
            ExcelGridCell formulaCell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B1");
            formulaCell.ValueText = "2";
            formulaCell.CellFormula!.CalculateCell = false;
            if (workbookLevel) {
                document.ConfigureFullCalculationOnOpen();
            } else {
                ExcelSheet.InsertWorksheetElement(sheet.WorksheetMetadataRoot, "sheetCalcPr")
                    .SetBooleanAttribute("fullCalcOnLoad", true);
            }

            ExcelFormulaCellInfo formula = Assert.Single(sheet.GetFormulaCells());

            Assert.True(formula.HasCachedValue);
            Assert.True(formula.IsDirty);
            Assert.True(formula.State.HasFlag(ExcelFormulaState.Dirty));
            Assert.True(formula.State.HasFlag(ExcelFormulaState.Deferred));
            Assert.False(formula.State.HasFlag(ExcelFormulaState.Evaluated));
        }

        /// <summary>Adds a connection with a cell-backed parameter and a worksheet query table through the workbook's own parts.</summary>
        private static void AddRawCellBackedConnection(ExcelDocument document, ExcelSheet sheet, string cellReference) {
            var connections = new Connections(
                new Connection(
                    new Parameters(new Parameter {
                        Name = "Input",
                        ParameterType = ParameterValues.Cell,
                        Cell = cellReference
                    }) { Count = 1U }) {
                    Id = 1U,
                    Name = "Query",
                    Type = 5U,
                    RefreshedVersion = 7
                });
            document.WorkbookPartRoot.AddNewPart(ExcelPartKind.Connections).Feed(Encoding.UTF8.GetBytes(connections.OuterXml));
            ExcelPartRef.WorksheetForMetadata(sheet).AddNewPart(ExcelPartKind.QueryTable)
                .Feed(Encoding.UTF8.GetBytes(new QueryTable { Name = "Query", ConnectionId = 1U }.OuterXml));
        }

        private static string? SavedConnectionParameterCell(ExcelDocument document) =>
            document.SdkWorkbookPart().ConnectionsPart!.Connections!.Descendants<Parameter>().Single().Cell?.Value;

        private static int[] SavedCommentVmlAnchor(ExcelSheet sheet) {
            using Stream stream = Assert.Single(sheet.SdkWorksheetPart().VmlDrawingParts).GetStream();
            XNamespace x = "urn:schemas-microsoft-com:office:excel";
            return Assert.Single(XDocument.Load(stream).Descendants(x + "Anchor"))
                .Value.Split(',')
                .Select(value => int.Parse(value.Trim(), System.Globalization.CultureInfo.InvariantCulture))
                .ToArray();
        }

        private static string? SavedHyperlinkLocation(ExcelSheet sheet) =>
            sheet.SdkWorksheetPart().Worksheet.GetFirstChild<Hyperlinks>()!.Elements<Hyperlink>().Single().Location?.Value;

        /// <summary>Writes a single named sheet view whose filter covers <paramref name="reference"/> into the worksheet's own part.</summary>
        private static void SetRawNamedSheetViewFilter(ExcelSheet sheet, string reference) {
            var views = new Xnsv.NamedSheetViews(new Xnsv.NamedSheetView(new Xnsv.NsvFilter {
                FilterId = "{956D1A31-7677-46F9-BA3B-C56A2CA5EB48}",
                Ref = reference
            }) {
                Name = "Saved filter",
                Id = "{82030999-1976-4F4D-A705-9218D481B69D}"
            });
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(sheet);
            ExcelPartRef part = worksheet.FirstPartOfKind(ExcelPartKind.NamedSheetViews);
            if (part.IsNone) part = worksheet.AddNewPart(ExcelPartKind.NamedSheetViews);
            part.SetRootMarkup(Encoding.UTF8.GetBytes(views.OuterXml));
        }

        private static string? SavedNamedSheetViewFilterRange(ExcelSheet sheet) =>
            sheet.SdkWorksheetPart().GetPartsOfType<NamedSheetViewsPart>().Single()
                .NamedSheetViews!.Descendants<Xnsv.NsvFilter>().Single().Ref?.Value;
    }
}
