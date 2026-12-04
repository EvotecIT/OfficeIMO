using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_RemapsSavedViewAndPaneTopLeftCells() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(5, 1).SetValue(1);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                Worksheet worksheet = GetWorksheetPartByName(package, "Data").Worksheet;
                SheetData sheetData = worksheet.GetFirstChild<SheetData>()!;
                worksheet.RemoveAllChildren<SheetViews>();
                worksheet.InsertBefore(new SheetViews(new SheetView(new Pane { TopLeftCell = "B5" }) {
                    WorkbookViewId = 0U,
                    TopLeftCell = "A5"
                }), sheetData);
                worksheet.Append(new CustomSheetViews(new CustomSheetView(new Pane { TopLeftCell = "D5" }) {
                    Guid = "{F6130417-5307-4383-8797-A7314A4C5764}",
                    TopLeftCell = "C5"
                }));
            });
            ExcelSheet sheet = document["Data"];
            void AssertViews() {
                using var snapshot = SdkPackageSnapshot.Open(document);
                Worksheet worksheet = snapshot.Worksheet("Data").Worksheet;
                SheetView normalView = Assert.Single(worksheet.Descendants<SheetView>());
                CustomSheetView customView = Assert.Single(worksheet.Descendants<CustomSheetView>());
                Assert.Equal("A6", normalView.TopLeftCell!.Value);
                Assert.Equal("B6", normalView.GetFirstChild<Pane>()!.TopLeftCell!.Value);
                Assert.Equal("C6", customView.TopLeftCell!.Value);
                Assert.Equal("D6", customView.GetFirstChild<Pane>()!.TopLeftCell!.Value);
            }

            sheet.InsertRows(3);

            AssertViews();

            sheet.DeleteRows(6);

            AssertViews();
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_PreflightsSavedViewTopLeftCells() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(1, 1).SetValue("Keep");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                Worksheet worksheet = GetWorksheetPartByName(package, "Data").Worksheet;
                SheetData sheetData = worksheet.GetFirstChild<SheetData>()!;
                worksheet.RemoveAllChildren<SheetViews>();
                worksheet.InsertBefore(new SheetViews(new SheetView {
                    WorkbookViewId = 0U,
                    TopLeftCell = $"A{ExcelA1.MaxRows}"
                }), sheetData);
            });
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(1));

            Assert.Contains("row limit", exception.Message);
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Equal($"A{ExcelA1.MaxRows}",
                    Assert.Single(snapshot.Worksheet("Data").Worksheet.Descendants<SheetView>()).TopLeftCell!.Value);
            }
            Assert.Equal("Keep", sheet.Cell(1, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_RewritesDrawingShapeTextLinksWorkbookWide() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(5, 1).SetValue("Moved");
            original.AddSheet("Dashboard");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                AddCellLinkedDrawingShape(package, "Data", 1U, "A5");
                AddCellLinkedDrawingShape(package, "Dashboard", 2U, "Data!A5");
            });

            document["Data"].InsertRows(5);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Equal("A6", CellLinkedDrawingShape(snapshot, "Data", 1U).TextLink!.Value);
                Assert.Equal("Data!A6", CellLinkedDrawingShape(snapshot, "Dashboard", 2U).TextLink!.Value);
            }
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_PreflightsDrawingShapeTextLinksWorkbookWide() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(1, 1).SetValue("Keep");
            original.AddSheet("Dashboard");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                AddCellLinkedDrawingShape(
                    package,
                    "Dashboard",
                    1U,
                    $"Data!A{ExcelA1.MaxRows}"));
            ExcelSheet data = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => data.InsertRows(1));

            Assert.Contains("row limit", exception.Message);
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Equal($"Data!A{ExcelA1.MaxRows}", CellLinkedDrawingShape(snapshot, "Dashboard", 1U).TextLink!.Value);
            }
            Assert.Equal("Keep", data.Cell(1, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanCountsOnlyChangedDrawingAnchors() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                AddCellLinkedDrawingShape(package, "Data", 1U, string.Empty));
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan unaffected = sheet.PlanInsertRows(10);
            Assert.DoesNotContain(
                unaffected.Impacts,
                impact => impact.Category == "drawings");

            ExcelRowMutationPlan affected = sheet.PlanInsertRows(1);
            ExcelMutationImpact drawings = Assert.Single(
                affected.Impacts,
                impact => impact.Category == "drawings");
            Assert.Equal(1, drawings.ItemCount);
        }

        private static Xdr.Shape CellLinkedDrawingShape(SdkPackageSnapshot snapshot, string sheetName, uint shapeId) =>
            snapshot.Worksheet(sheetName).DrawingsPart!.WorksheetDrawing.Descendants<Xdr.Shape>()
                .Single(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Id?.Value == shapeId);

        private static void AddCellLinkedDrawingShape(
            SpreadsheetDocument package,
            string sheetName,
            uint shapeId,
            string textLink) {
            WorksheetPart worksheetPart = GetWorksheetPartByName(package, sheetName);
            DrawingsPart drawingsPart = worksheetPart.DrawingsPart
                ?? worksheetPart.AddNewPart<DrawingsPart>();
            drawingsPart.WorksheetDrawing ??= new Xdr.WorksheetDrawing();
            if (!worksheetPart.Worksheet
                .Elements<DocumentFormat.OpenXml.Spreadsheet.Drawing>()
                .Any()) {
                worksheetPart.Worksheet.Append(
                    new DocumentFormat.OpenXml.Spreadsheet.Drawing {
                        Id = worksheetPart.GetIdOfPart(drawingsPart)
                    });
            }

            var shape = new Xdr.Shape(
                new Xdr.NonVisualShapeProperties(
                    new Xdr.NonVisualDrawingProperties {
                        Id = shapeId,
                        Name = $"Linked shape {shapeId}"
                    },
                    new Xdr.NonVisualShapeDrawingProperties()),
                new Xdr.ShapeProperties(
                    new A.PresetGeometry(new A.AdjustValueList()) {
                        Preset = A.ShapeTypeValues.Rectangle
                    })) {
                TextLink = textLink
            };
            drawingsPart.WorksheetDrawing.Append(
                new Xdr.OneCellAnchor(
                    new Xdr.FromMarker(
                        new Xdr.ColumnId("0"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("0"),
                        new Xdr.RowOffset("0")),
                    new Xdr.Extent { Cx = 9525L, Cy = 9525L },
                    shape,
                    new Xdr.ClientData()));
            drawingsPart.WorksheetDrawing.Save();
            worksheetPart.Worksheet.Save();
        }
    }
}
