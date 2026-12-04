using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xunit;
using Cx = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using Threaded = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_MutationSnapshot_RestoresThreadedCommentsAndChartsheetChartExRoots() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").AddThreadedComment("B1", "Keep", "Tester");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package =>
                AddChartsheetExtendedFormula(package, "Chart", "Data!B1"));
            ExcelSheet data = document.GetSheet("Data");
            using var cancellation = new CancellationTokenSource();

            Assert.Throws<OperationCanceledException>(() => data.ApplyTransactionalMutation(_ => {
                OfficeXmlNode threaded = data.WorksheetPart.FirstPartOfKind(ExcelPartKind.ThreadedComments).Root;
                Assert.Single(ElementsByLocalName(threaded, "threadedComment")).SetAttribute("ref", "C1");
                OfficeXmlNode chart = ExcelPartRef.ChartsheetParts(document).Single()
                    .FirstPartOfKind(ExcelPartKind.Drawings)
                    .FirstPartOfKind(ExcelPartKind.ExtendedChart).Root;
                Assert.Single(ElementsByLocalName(chart, "f")).SetInnerText("Data!C1");
                cancellation.Cancel();
            }, 0, new ExcelMutationPlanOptions(), cancellation.Token));

            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            WorksheetThreadedCommentsPart threadedPart = Assert.Single(snapshot.Worksheet("Data").WorksheetThreadedCommentsParts);
            Assert.Equal("B1", Assert.Single(threadedPart.ThreadedComments!
                .Elements<Threaded.ThreadedComment>()).Ref!.Value);
            Assert.Equal("Data!B1", Assert.Single(ReadChartsheetExtendedChart(snapshot, "Chart").ChartSpace!
                .Descendants(), element => element.LocalName == "f").InnerText);
        }

        [Fact]
        public void Test_StructuralMutations_RejectAffectedThreeDimensionalReferencesOnly() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Q1");
            source.AddSheet("Q2");
            source.AddSheet("Q3");
            source.AddSheet("Q4").Cell(1, 2).SetValue(1);
            source.AddSheet("Outside");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package =>
                AddChartsheetExtendedFormula(package, "Quarterly Chart", "'Q1:Q4'!B1"));
            ExcelSheet first = document.GetSheet("Q1");
            ExcelSheet second = document.GetSheet("Q2");
            ExcelSheet third = document.GetSheet("Q3");
            ExcelSheet fourth = document.GetSheet("Q4");
            ExcelSheet outside = document.GetSheet("Outside");

            Assert.Contains("3-D reference", Assert.Throws<InvalidOperationException>(
                () => first.PlanInsertRows(1)).Message);
            Assert.Contains("3-D reference", Assert.Throws<InvalidOperationException>(
                () => second.PlanInsertColumns(1)).Message);
            Assert.Contains("3-D reference", Assert.Throws<InvalidOperationException>(
                () => third.PlanInsertCells("A1", ExcelCellShiftDirection.Right)).Message);
            Assert.Contains("3-D reference", Assert.Throws<InvalidOperationException>(
                () => fourth.PlanMoveRange("B1", "C1")).Message);

            Assert.NotNull(second.PlanCopyRange("A1", "B1"));
            Assert.NotNull(outside.PlanInsertColumns(1));
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            Assert.Equal("'Q1:Q4'!B1", Assert.Single(ReadChartsheetExtendedChart(snapshot, "Quarterly Chart").ChartSpace!
                .Descendants(), element => element.LocalName == "f").InnerText);
        }

        private static void AddChartsheetExtendedFormula(
            SpreadsheetDocument package,
            string sheetName,
            string formula) {
            WorkbookPart workbookPart = package.WorkbookPart!;
            ChartsheetPart chartsheetPart = workbookPart.AddNewPart<ChartsheetPart>();
            DrawingsPart drawingsPart = chartsheetPart.AddNewPart<DrawingsPart>();
            drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing();
            chartsheetPart.Chartsheet = new Chartsheet(
                new DocumentFormat.OpenXml.Spreadsheet.Drawing {
                    Id = chartsheetPart.GetIdOfPart(drawingsPart)
                });
            Sheets sheets = workbookPart.Workbook!.Sheets!;
            uint nextSheetId = sheets.Elements<Sheet>()
                .Max(sheet => sheet.SheetId?.Value ?? 0U) + 1U;
            sheets.Append(new Sheet {
                Id = workbookPart.GetIdOfPart(chartsheetPart),
                SheetId = nextSheetId,
                Name = sheetName
            });
            ExtendedChartPart chartPart = drawingsPart.AddNewPart<ExtendedChartPart>();
            chartPart.ChartSpace = new Cx.ChartSpace(new Cx.Formula(formula));
        }

        /// <summary>The elements below <paramref name="root"/> with <paramref name="localName"/>, in any namespace.</summary>
        private static List<OfficeXmlNode> ElementsByLocalName(OfficeXmlNode root, string localName) {
            var found = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in root.Children()) {
                if (child.LocalName == localName) found.Add(child);
                found.AddRange(ElementsByLocalName(child, localName));
            }
            return found;
        }

        private static ExtendedChartPart ReadChartsheetExtendedChart(SdkPackageSnapshot snapshot, string sheetName) {
            Sheet entry = snapshot.WorkbookPart.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name?.Value == sheetName);
            var chartsheetPart = (ChartsheetPart)snapshot.WorkbookPart.GetPartById(entry.Id!.Value!);
            return Assert.Single(chartsheetPart.DrawingsPart!.ExtendedChartParts);
        }
    }
}
