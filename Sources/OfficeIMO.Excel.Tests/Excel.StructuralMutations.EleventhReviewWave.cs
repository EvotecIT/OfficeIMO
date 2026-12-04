using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ConnectionParameters_FollowTheirQualifiedWorksheetAcrossOwners() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            source.AddSheet("Config");
            using ExcelDocument document = LoadWithCellBackedConnection(source, "Data", "Config!A2");
            ExcelSheet data = document.GetSheet("Data");
            ExcelSheet config = document.GetSheet("Config");
            Assert.DoesNotContain(data.PlanInsertRows(2).Impacts, item => item.Category == "connection-parameters");
            Assert.Contains(config.PlanInsertRows(2).Impacts, item => item.Category == "connection-parameters" && item.ItemCount == 1);

            data.InsertRows(2);
            Assert.Equal("Config!A2", ReadConnectionParameter(document).Cell!.Value);

            config.InsertRows(2);
            Assert.Equal("Config!A3", ReadConnectionParameter(document).Cell!.Value);
            config.InsertColumnsTransactional(1);
            Assert.Equal("Config!B3", ReadConnectionParameter(document).Cell!.Value);
            config.Range("B3").MoveTo("C4");
            Assert.Equal("Config!C4", ReadConnectionParameter(document).Cell!.Value);
        }

        [Fact]
        public void Test_RangeMutations_RejectPartialPivotCacheSources() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                PivotTableCacheDefinitionPart cachePart =
                    package.WorkbookPart!.AddNewPart<PivotTableCacheDefinitionPart>();
                cachePart.PivotCacheDefinition = new PivotCacheDefinition(
                    new CacheSource(new WorksheetSource { Sheet = "Data", Reference = "A1:B4" }) {
                        Type = SourceValues.Worksheet
                    });
            });
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException move = Assert.Throws<InvalidOperationException>(() =>
                sheet.Range("A1:A4").MoveTo("C1"));
            Assert.Contains("pivot cache source", move.Message, StringComparison.OrdinalIgnoreCase);
            InvalidOperationException shift = Assert.Throws<InvalidOperationException>(() =>
                sheet.InsertCells("A2:A3", ExcelCellShiftDirection.Right));
            Assert.Contains("pivot cache source", shift.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_CellShifts_RejectWorkbookVmlControls() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            using ExcelDocument document = LoadWithDialogSheetButton(source, "Data!$A$2");
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.InsertCells("A2", ExcelCellShiftDirection.Right));
            Assert.Contains("form controls", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_TableResize_RemapSortRangesAndRequestsFullCalculation() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(1, 1).SetValue("A");
            sourceSheet.Cell(1, 2).SetValue("B");
            sourceSheet.Cell(2, 1).SetValue(1);
            sourceSheet.Cell(2, 2).SetValue(2);
            sourceSheet.Cell(1, 4).SetFormula("SUM(Sales[A])");
            sourceSheet.AddTable("A1:B2", true, "Sales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Table table = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts).Table!;
                table.Append(new SortState(
                    new SortCondition { Reference = "A2:A2" }) { Reference = "A2:B2" });
                CalculationChainPart chainPart = package.WorkbookPart.AddNewPart<CalculationChainPart>();
                chainPart.CalculationChain = new CalculationChain(
                    new CalculationCell { CellReference = "A2", SheetId = 0 });
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.ResizeTable("Sales", "A1:B5");

            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            SortState sortState = Assert.Single(snapshot.Worksheet("Data").TableDefinitionParts).Table!
                .GetFirstChild<SortState>()!;
            Assert.Equal("A2:B5", sortState.Reference!.Value);
            Assert.Equal("A2:A5", Assert.Single(sortState.Elements<SortCondition>()).Reference!.Value);
            Assert.Null(snapshot.WorkbookPart.CalculationChainPart);
            CalculationProperties properties = snapshot.WorkbookPart.Workbook!
                .GetFirstChild<CalculationProperties>()!;
            Assert.True(properties.ForceFullCalculation?.Value ?? false);
            Assert.True(properties.FullCalculationOnLoad?.Value ?? false);
        }

        /// <summary>Loads a copy of the workbook whose connection has cell-backed parameters and a query table on <paramref name="sheetName"/>.</summary>
        private static ExcelDocument LoadWithCellBackedConnection(
            ExcelDocument document,
            string sheetName,
            string cellReference,
            int extraParameters = 0) =>
            SdkPackageSnapshot.EditAndLoad(document, package => {
                var parameters = new Parameters(new Parameter {
                    Name = "Input",
                    ParameterType = ParameterValues.Cell,
                    Cell = cellReference
                });
                for (int index = 0; index < extraParameters; index++) {
                    parameters.Append(new Parameter {
                        Name = "Input" + index,
                        ParameterType = ParameterValues.Cell,
                        Cell = cellReference
                    });
                }
                parameters.Count = (uint)parameters.Elements<Parameter>().Count();
                ConnectionsPart connectionsPart = package.WorkbookPart!.AddNewPart<ConnectionsPart>();
                connectionsPart.Connections = new Connections(
                    new Connection(parameters) {
                        Id = 1U,
                        Name = "Query",
                        Type = 5U,
                        RefreshedVersion = 7
                    });
                Sheet entry = package.WorkbookPart.Workbook!.Sheets!.Elements<Sheet>().First(item => item.Name?.Value == sheetName);
                var worksheetPart = (WorksheetPart)package.WorkbookPart.GetPartById(entry.Id!.Value!);
                QueryTablePart queryTablePart = worksheetPart.AddNewPart<QueryTablePart>();
                queryTablePart.QueryTable = new QueryTable {
                    Name = "Query",
                    ConnectionId = 1U
                };
            });

        /// <summary>The parameters of the first connection, read from the workbook's current saved package.</summary>
        private static Parameters ReadConnectionParameters(ExcelDocument document) {
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            return (Parameters)snapshot.WorkbookPart.ConnectionsPart!.Connections!
                .Descendants<Parameters>().First().CloneNode(true);
        }

        /// <summary>The first connection parameter, read from the workbook's current saved package.</summary>
        private static Parameter ReadConnectionParameter(ExcelDocument document) =>
            ReadConnectionParameters(document).Elements<Parameter>().First();

        /// <summary>Loads a copy of the workbook with a dialog sheet whose VML button links to <paramref name="fmlaLink"/>.</summary>
        private static ExcelDocument LoadWithDialogSheetButton(ExcelDocument document, string fmlaLink) =>
            SdkPackageSnapshot.EditAndLoad(document, package => {
                DialogsheetPart dialogPart = package.WorkbookPart!.AddNewPart<DialogsheetPart>();
                dialogPart.DialogSheet = new DialogSheet();
                VmlDrawingPart vmlPart = dialogPart.AddNewPart<VmlDrawingPart>();
                XNamespace vml = "urn:schemas-microsoft-com:vml";
                XNamespace excel = "urn:schemas-microsoft-com:office:excel";
                var vmlDocument = new XDocument(
                    new XElement("xml",
                        new XAttribute(XNamespace.Xmlns + "v", vml),
                        new XAttribute(XNamespace.Xmlns + "x", excel),
                        new XElement(vml + "shape",
                            new XElement(excel + "ClientData",
                                new XAttribute("ObjectType", "Button"),
                                new XElement(excel + "FmlaLink", fmlaLink)))));
                using Stream stream = vmlPart.GetStream(FileMode.Create, FileAccess.Write);
                vmlDocument.Save(stream);
            });

        [Fact]
        public void Test_RangeMove_ReplacesDestinationHyperlinksAndRelationships() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.SetHyperlink(1, 1, "https://source.example/", display: "Source", style: false);
            sheet.SetHyperlink(1, 2, "https://destination.example/", display: "Destination", style: false);

            sheet.Range("A1").MoveTo("B1");

            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            WorksheetPart worksheetPart = snapshot.Worksheet("Data");
            Hyperlink hyperlink = Assert.Single(worksheetPart.Worksheet!
                .GetFirstChild<Hyperlinks>()!.Elements<Hyperlink>());
            Assert.Equal("B1", hyperlink.Reference!.Value);
            Assert.Single(worksheetPart.HyperlinkRelationships);
            Assert.Equal("https://source.example/", worksheetPart.HyperlinkRelationships.Single().Uri.AbsoluteUri);
        }

        [Fact]
        public void Test_RangeMove_IgnoresAbsoluteAnchoredImages() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            try {
                byte[] imageBytes = File.ReadAllBytes(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                using (var document = ExcelDocument.Create(path)) {
                    ExcelSheet sheet = document.AddSheet("Data");
                    sheet.Cell(1, 1).SetValue("Move");
                    sheet.AddImage(1, 1, imageBytes, new OfficeIMO.Excel.ExcelImageOptions {
                        ContentType = "image/png",
                        Width = OfficeIMO.OfficeLength.Pixels(16),
                        Height = OfficeIMO.OfficeLength.Pixels(16)
                    });
                    document.Save();
                }
                using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                    Xdr.WorksheetDrawing drawing = package.WorkbookPart!.WorksheetParts.Single()
                        .DrawingsPart!.WorksheetDrawing!;
                    Xdr.OneCellAnchor oneCell = Assert.Single(drawing.Elements<Xdr.OneCellAnchor>());
                    var absolute = new Xdr.AbsoluteAnchor(
                        new Xdr.Position { X = 0L, Y = 0L },
                        (Xdr.Extent)oneCell.Extent!.CloneNode(true),
                        (Xdr.Picture)oneCell.Descendants<Xdr.Picture>().Single().CloneNode(true),
                        new Xdr.ClientData());
                    oneCell.Remove();
                    drawing.Append(absolute);
                    drawing.Save();
                }
                using (var document = ExcelDocument.Load(path)) {
                    ExcelSheet sheet = document["Data"];
                    Assert.True(Assert.Single(sheet.Images).HasAbsoluteAnchor);
                    sheet.Range("A1").MoveTo("B1");
                    Assert.True(Assert.Single(sheet.Images).HasAbsoluteAnchor);
                }
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }
    }
}
