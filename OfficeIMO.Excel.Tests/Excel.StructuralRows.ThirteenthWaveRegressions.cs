using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using C15 = DocumentFormat.OpenXml.Office2013.Drawing.Chart;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_RewritesClassicChartExtensionFormulasOnOtherSheets() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(5, 1).SetValue(1);
            ExcelSheet originalSummary = original.AddSheet("Summary");
            originalSummary.Cell(1, 1).SetValue("Category");
            originalSummary.Cell(1, 2).SetValue("Value");
            originalSummary.Cell(2, 1).SetValue("One");
            originalSummary.Cell(2, 2).SetValue(1);
            originalSummary.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                ChartPart chartPart = Assert.Single(GetWorksheetPartByName(package, "Summary").DrawingsPart!.ChartParts);
                chartPart.ChartSpace.Append(
                    new C.ExtensionList(
                        new C.Extension(
                            new C15.DataLabelsRange(new C15.Formula("Data!A5:A6"))) {
                            Uri = "{02D57815-91ED-43cb-92C2-25804820EDAC}"
                        }));
                chartPart.ChartSpace.Save();
            });

            document["Data"].InsertRows(5);

            using var snapshot = SdkPackageSnapshot.Open(document);
            ChartPart savedChart = Assert.Single(snapshot.Worksheet("Summary").DrawingsPart!.ChartParts);
            // The SDK only types datalabelsRange inside series extensions, so match it by name here.
            OpenXmlElement range = Assert.Single(savedChart.ChartSpace.Descendants(), element => element.LocalName == "datalabelsRange");
            Assert.Equal("Data!A6:A7", Assert.Single(range.ChildElements, element => element.LocalName == "f").InnerText);
        }

        [Fact]
        public void Test_StructuralRows_RejectsCrossSheetFormControlLinksAtomically() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(5, 1).SetValue("Keep");
            original.AddSheet("Summary");
            XNamespace v = "urn:schemas-microsoft-com:vml";
            XNamespace x = "urn:schemas-microsoft-com:office:excel";
            var vml = new XDocument(
                new XElement(v + "xml",
                    new XElement(v + "shape",
                        new XElement(x + "ClientData",
                            new XAttribute("ObjectType", "Checkbox"),
                            new XElement(x + "FmlaLink", "Data!A5"),
                            new XElement(x + "Row", "0"),
                            new XElement(x + "Column", "0")))));
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                WorksheetPart summaryPart = GetWorksheetPartByName(package, "Summary");
                VmlDrawingPart vmlPart = summaryPart.AddNewPart<VmlDrawingPart>();
                summaryPart.Worksheet.Append(new LegacyDrawing { Id = summaryPart.GetIdOfPart(vmlPart) });
                using Stream stream = vmlPart.GetStream(FileMode.Create, FileAccess.Write);
                vml.Save(stream);
            });
            ExcelSheet data = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => data.InsertRows(5));

            Assert.Contains("cross-sheet links", exception.Message);
            Assert.Equal("Keep", data.Cell(5, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_RemovesScenariosWhenResultRangeIsDeleted() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Cell(1, 2).SetValue(1);
            originalSheet.Cell(5, 1).SetValue(2);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                GetWorksheetPartByName(package, "Data").Worksheet.Append(
                    new Scenarios(new Scenario(
                        new InputCells { CellReference = "B1", Val = "1" }) {
                        Name = "Survives",
                        Count = 1U
                    }) {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A5" }
                    }));
            ExcelSheet sheet = document["Data"];

            sheet.DeleteRows(5);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Null(snapshot.Worksheet("Data").Worksheet.GetFirstChild<Scenarios>());
            }
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_MaterializesOverflowedSharedFormulaFollowersAsRefErrors() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet other = document.AddSheet("Other");
            other.Cell(1, 1).SetValue("Delete");
            ExcelWorksheetGrid grid = data.GetOrCreateSheetData();
            var ownerRow = new ExcelGridRow { RowIndex = (uint)(ExcelA1.MaxRows - 1) };
            ownerRow.Append(
                new ExcelGridCell {
                    Reference = $"A{ExcelA1.MaxRows - 1}",
                    CellFormula = new ExcelGridFormula($"B{ExcelA1.MaxRows}") {
                        FormulaType = ExcelFormulaKind.Shared,
                        SharedIndex = 91U,
                        Reference = $"A{ExcelA1.MaxRows - 1}:A{ExcelA1.MaxRows}"
                    }
                });
            var followerRow = new ExcelGridRow { RowIndex = (uint)ExcelA1.MaxRows };
            followerRow.Append(
                new ExcelGridCell {
                    Reference = $"A{ExcelA1.MaxRows}",
                    CellFormula = new ExcelGridFormula {
                        FormulaType = ExcelFormulaKind.Shared,
                        SharedIndex = 91U
                    }
                });
            grid.Append(ownerRow);
            grid.Append(followerRow);

            other.DeleteRows(1);

            ExcelGridFormula follower = Assert.Single(followerRow.Cells()).CellFormula!;
            Assert.Equal("#REF!", follower.Text);
            Assert.Null(follower.FormulaType);
            Assert.Null(follower.SharedIndex);
        }
    }
}
