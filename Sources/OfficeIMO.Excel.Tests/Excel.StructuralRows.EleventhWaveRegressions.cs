using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using C15 = DocumentFormat.OpenXml.Office2013.Drawing.Chart;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_PreflightsUnqualifiedLocalChartFormulas() {
            using var created = ExcelDocument.Create(new MemoryStream());
            AddEleventhWaveChartSheet(created);
            using var document = EditSheetPartAndLoad(created, "Data", part =>
                Assert.Single(part.DrawingsPart!.ChartParts).ChartSpace.Descendants<C.Formula>().First().Text = $"A{ExcelA1.MaxRows}");
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(1));

            Assert.Contains("row limit", exception.Message);
            Assert.Equal($"A{ExcelA1.MaxRows}", Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.ChartParts)
                .ChartSpace.Descendants<C.Formula>().First().Text);
            Assert.Equal("Category", sheet.Cell(1, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_DoesNotPreflightStationaryOneCellToMarker() {
            using var created = ExcelDocument.Create(new MemoryStream());
            AddEleventhWaveChartSheet(created);
            using var document = EditSheetPartAndLoad(created, "Data", part => {
                Xdr.WorksheetDrawing drawing = part.DrawingsPart!.WorksheetDrawing!;
                Xdr.OneCellAnchor oneCellAnchor = Assert.Single(drawing.Elements<Xdr.OneCellAnchor>());
                var oneCellPlacement = new Xdr.TwoCellAnchor(
                    new Xdr.FromMarker(
                        new Xdr.ColumnId("3"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("0"),
                        new Xdr.RowOffset("0")),
                    new Xdr.ToMarker(
                        new Xdr.ColumnId("8"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId((ExcelA1.MaxRows - 1).ToString()),
                        new Xdr.RowOffset("0")),
                    oneCellAnchor.GetFirstChild<Xdr.GraphicFrame>()!.CloneNode(true),
                    new Xdr.ClientData()) {
                    EditAs = Xdr.EditAsValues.OneCell
                };
                oneCellAnchor.Remove();
                drawing.Append(oneCellPlacement);
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(3);

            Xdr.TwoCellAnchor saved = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.WorksheetDrawing!
                .Elements<Xdr.TwoCellAnchor>());
            Assert.Equal("0", saved.FromMarker!.RowId!.Text);
            Assert.Equal((ExcelA1.MaxRows - 1).ToString(), saved.ToMarker!.RowId!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RemapsStationaryCommentVmlBoxAnchor() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").SetComment(1, 1, "Keep", author: "Tester");
            XNamespace v = "urn:schemas-microsoft-com:vml";
            XNamespace x = "urn:schemas-microsoft-com:office:excel";
            using var document = EditSheetPartAndLoad(created, "Data", part => {
                VmlDrawingPart vmlPart = Assert.Single(part.VmlDrawingParts);
                XDocument vml;
                using (Stream stream = vmlPart.GetStream()) {
                    vml = XDocument.Load(stream);
                }
                XElement clientData = Assert.Single(vml.Root!.Elements(v + "shape"))
                    .Element(x + "ClientData")!;
                clientData.SetElementValue(x + "Anchor", "0, 0, 0, 0, 2, 0, 3, 0");
                using (Stream stream = vmlPart.GetStream(FileMode.Create, FileAccess.Write)) {
                    vml.Save(stream);
                }
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(3);

            using Stream shiftedStream = Assert.Single(sheet.SdkWorksheetPart().VmlDrawingParts).GetStream();
            XDocument shifted = XDocument.Load(shiftedStream);
            XElement shiftedClientData = Assert.Single(shifted.Root!.Elements(v + "shape"))
                .Element(x + "ClientData")!;
            Assert.Equal("0, 0, 0, 0, 2, 0, 4, 0", shiftedClientData.Element(x + "Anchor")!.Value);
            Assert.Equal("0", shiftedClientData.Element(x + "Row")!.Value);
            Assert.True(sheet.HasComment(1, 1));
        }

        [Fact]
        public void Test_StructuralRows_RemapsSparklineGroupDateAxisFormulaWorkbookWide() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet authoredData = created.AddSheet("Data");
            ExcelSheet authoredSummary = created.AddSheet("Summary");
            authoredData.Cell(5, 1).SetValue(1);
            authoredData.Cell(6, 1).SetValue(2);
            authoredSummary.AddSparklines("'Data'!A5:A6", "A1");
            using var document = EditSheetPartAndLoad(created, "Summary", part =>
                Assert.Single(part.Worksheet.Descendants<X14.SparklineGroup>()).Formula = new Xm.Formula("'Data'!A5:A6"));
            ExcelSheet data = document["Data"];
            ExcelSheet summary = document["Summary"];

            data.InsertRows(5);

            X14.SparklineGroup group = Assert.Single(summary.SdkWorksheetPart().Worksheet.Descendants<X14.SparklineGroup>());
            Assert.Equal("'Data'!A6:A7", group.Formula!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RejectsMacroSheetsAtomically() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(2, 1).SetValue("Keep");
            using var document = SdkPackageSnapshot.EditAndLoad(created, package =>
                package.WorkbookPart!.AddNewPart<MacroSheetPart>());
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(2));

            Assert.Contains("macro sheets", exception.Message);
            Assert.Equal("Keep", sheet.Cell(2, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_RejectsLegacyRevisionTrackingAtomically() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(2, 1).SetValue("Keep");
            using var document = SdkPackageSnapshot.EditAndLoad(created, package =>
                package.WorkbookPart!.AddNewPart<WorkbookRevisionHeaderPart>());
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(2));

            Assert.Contains("revision tracking", exception.Message);
            Assert.Equal("Keep", sheet.Cell(2, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_RewritesSheetNamesContainingDoubleQuotes() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("Data\"Set");
            ExcelSheet summary = document.AddSheet("Summary");
            data.Cell(5, 1).SetValue(1);
            summary.Cell(1, 1).SetFormula("'Data\"Set'!A5");

            data.InsertRows(5);

            ExcelGridCell formulaCell = ExcelWorksheetScan.Cells(summary.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "A1");
            Assert.Equal("'Data\"Set'!A6", formulaCell.CellFormula!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RewritesClassicChartExtensionFormulas() {
            using var created = ExcelDocument.Create(new MemoryStream());
            AddEleventhWaveChartSheet(created);
            using var document = EditSheetPartAndLoad(created, "Data", part =>
                Assert.Single(part.DrawingsPart!.ChartParts).ChartSpace.Append(
                    new C.ExtensionList(
                        new C.Extension(
                            new C15.DataLabelsRange(new C15.Formula("A5:A6"))) {
                            Uri = "{02D57815-91ED-43cb-92C2-25804820EDAC}"
                        })));
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(5);

            // The SDK keeps chart-space extension content unparsed, so read the saved chart markup.
            XNamespace c15 = "http://schemas.microsoft.com/office/drawing/2012/chart";
            using Stream chart = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.ChartParts).GetStream();
            Assert.Equal("A6:A7", Assert.Single(XDocument.Load(chart).Descendants(c15 + "f")).Value);
        }

        private static void AddEleventhWaveChartSheet(ExcelDocument document) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Category");
            sheet.Cell(1, 2).SetValue("Value");
            sheet.Cell(2, 1).SetValue("One");
            sheet.Cell(2, 2).SetValue(1);
            sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
        }

        /// <summary>Saves the workbook, edits one worksheet part of the saved package with the SDK and loads the result.</summary>
        private static ExcelDocument EditSheetPartAndLoad(ExcelDocument document, string sheetName, Action<WorksheetPart> edit) =>
            SdkPackageSnapshot.EditAndLoad(document, package => {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(sheet => sheet.Name?.Value == sheetName);
                edit((WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!));
            });
    }
}
