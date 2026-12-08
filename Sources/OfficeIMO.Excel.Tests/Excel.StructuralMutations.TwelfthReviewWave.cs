using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_RangeMove_RejectsPartialDestinationHyperlinkRanges() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet createdSheet = created.AddSheet("Data");
            createdSheet.Cell(1, 1).Value("Move");
            createdSheet.SetHyperlink(1, 2, "https://destination.example/", display: "Destination", style: false);
            using var document = SdkPackageSnapshot.EditAndLoad(created, package =>
                Assert.Single(package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Hyperlink>()).Reference = "B1:D1");
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.Range("A1").MoveTo("B1"));

            Assert.Contains("partially overwrite hyperlink", exception.Message, StringComparison.OrdinalIgnoreCase);
            WorksheetPart saved = sheet.SdkWorksheetPart();
            Assert.Equal("B1:D1", Assert.Single(saved.Worksheet.Descendants<Hyperlink>()).Reference!.Value);
            Assert.Single(saved.HyperlinkRelationships);
        }

        [Fact]
        public void Test_MutationRollback_RestoresDeletedHyperlinkRelationships() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.SetHyperlink(1, 1, "https://rollback.example/", display: "Rollback", style: false);
            string relationshipId = Assert.Single(ExcelPartRef.WorksheetForMetadata(sheet).Hyperlinks()).Id;
            using var cancellation = new CancellationTokenSource();

            Assert.Throws<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(_ => {
                ExcelPartRef.WorksheetForMetadata(sheet).RemoveHyperlink(relationshipId);
                cancellation.Cancel();
            }, 0, new ExcelMutationPlanOptions(), cancellation.Token));

            WorksheetPart saved = sheet.SdkWorksheetPart();
            HyperlinkRelationship restored = Assert.Single(saved.HyperlinkRelationships);
            Assert.Equal(relationshipId, restored.Id);
            Assert.Equal("https://rollback.example/", restored.Uri.AbsoluteUri);
            Assert.Equal(relationshipId, Assert.Single(saved.Worksheet
                .Descendants<Hyperlink>()).Id!.Value);
        }

        [Fact]
        public void Test_ColumnCellAndMoveMutations_RemapViewScenarioAndWorkbookSources() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet createdData = created.AddSheet("Data");
            created.AddSheet("Summary");
            createdData.Cell(2, 2).Value(1);
            createdData.Cell(3, 3).Value(2);
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Worksheet SheetNamed(string name) {
                    Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == name);
                    return Assert.IsType<Worksheet>(((WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!)).Worksheet);
                }

                Worksheet dataWorksheet = SheetNamed("Data");
                var view = new SheetView(
                    new Pane { TopLeftCell = "B2" },
                    new Selection {
                        ActiveCell = "B2",
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "B2:C3" }
                    }) {
                    WorkbookViewId = 0U,
                    TopLeftCell = "B2"
                };
                dataWorksheet.RemoveAllChildren<SheetViews>();
                dataWorksheet.InsertBefore(new SheetViews(view), dataWorksheet.GetFirstChild<SheetData>());
                dataWorksheet.Append(new Scenarios(
                    new Scenario(new InputCells { CellReference = "B2", Val = "10" }) { Name = "Case", Count = 1U }) {
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "B2:C3" }
                });
                dataWorksheet.Append(new DataConsolidate(
                    new DataReferences(new DataReference { Sheet = "Data", Reference = "B2:C3" }) { Count = 1U }) {
                    Function = DataConsolidateFunctionValues.Sum
                });
                SheetNamed("Summary").Append(new DataConsolidate(
                    new DataReferences(new DataReference { Sheet = "Data", Reference = "B2:C3" }) { Count = 1U }) {
                    Function = DataConsolidateFunctionValues.Sum
                });
                workbookPart.Workbook.Append(new WebPublishItems(new WebPublishItem {
                    Id = 1U,
                    DivId = "Data_1",
                    SourceType = WebSourceValues.Range,
                    SourceObject = "Data",
                    SourceRef = "B2:C3",
                    DestinationFile = "published.htm"
                }) { Count = 1U });
            });
            ExcelSheet data = document["Data"];

            data.InsertColumnsTransactional(1);
            var saved = SavedViewScenarioAndWorkbookSources(document);
            Assert.Equal("C2", saved.View.TopLeftCell!.Value);
            Assert.Equal("C2", saved.View.Pane!.TopLeftCell!.Value);
            Assert.Equal("C2", saved.View.GetFirstChild<Selection>()!.ActiveCell!.Value);
            Assert.Equal("C2:D3", saved.View.GetFirstChild<Selection>()!.SequenceOfReferences!.InnerText);
            Assert.Equal("C2", saved.Input.CellReference!.Value);
            Assert.Equal("C2:D3", saved.LocalConsolidationSource.Reference!.Value);
            Assert.Equal("C2:D3", saved.ConsolidationSource.Reference!.Value);
            Assert.Equal("C2:D3", saved.PublishItem.SourceRef!.Value);

            data.InsertCells("C2:D3", ExcelCellShiftDirection.Right);
            saved = SavedViewScenarioAndWorkbookSources(document);
            Assert.Equal("E2", saved.View.TopLeftCell!.Value);
            Assert.Equal("E2", saved.Input.CellReference!.Value);
            Assert.Equal("E2:F3", saved.LocalConsolidationSource.Reference!.Value);
            Assert.Equal("E2:F3", saved.ConsolidationSource.Reference!.Value);
            Assert.Equal("E2:F3", saved.PublishItem.SourceRef!.Value);

            data.Range("E2:F3").MoveTo("G4");
            saved = SavedViewScenarioAndWorkbookSources(document);
            Assert.Equal("G4", saved.View.TopLeftCell!.Value);
            Assert.Equal("G4", saved.View.Pane!.TopLeftCell!.Value);
            Assert.Equal("G4", saved.View.GetFirstChild<Selection>()!.ActiveCell!.Value);
            Assert.Equal("G4:H5", saved.View.GetFirstChild<Selection>()!.SequenceOfReferences!.InnerText);
            Assert.Equal("G4", saved.Input.CellReference!.Value);
            Assert.Equal("G4:H5", saved.LocalConsolidationSource.Reference!.Value);
            Assert.Equal("G4:H5", saved.ConsolidationSource.Reference!.Value);
            Assert.Equal("G4:H5", saved.PublishItem.SourceRef!.Value);
        }

        private static (SheetView View, InputCells Input, DataReference LocalConsolidationSource, DataReference ConsolidationSource, WebPublishItem PublishItem)
            SavedViewScenarioAndWorkbookSources(ExcelDocument document) {
            using var snapshot = SdkPackageSnapshot.Open(document);
            Worksheet data = snapshot.Worksheet("Data").Worksheet;
            Worksheet summary = snapshot.Worksheet("Summary").Worksheet;
            SheetView view = Assert.Single(data.GetFirstChild<SheetViews>()!.Elements<SheetView>());
            InputCells input = Assert.Single(data.Descendants<InputCells>());
            DataReference localSource = Assert.Single(data.Descendants<DataReference>());
            DataReference summarySource = Assert.Single(summary.Descendants<DataReference>());
            // webPublishItems is not a schema child of workbook, so the SDK reads the saved copy as unknown elements.
            OpenXmlElement savedPublishItem = Assert.Single(snapshot.WorkbookPart.Workbook.Descendants(),
                element => element.LocalName == "webPublishItem");
            var publishItem = new WebPublishItem { SourceRef = savedPublishItem.GetAttribute("sourceRef", string.Empty).Value };
            return (
                (SheetView)view.CloneNode(true),
                (InputCells)input.CloneNode(true),
                (DataReference)localSource.CloneNode(true),
                (DataReference)summarySource.CloneNode(true),
                publishItem);
        }

        [Fact]
        public void Test_NamedStyleRedefinition_RejectsAmbiguousSharedStyleFormat() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet createdSheet = created.AddSheet("Data");
            createdSheet.Cell(1, 1).Value("Source");
            createdSheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("C6EFCE"));
            uint normalFormatId = 0U;
            string normalFormatXml = string.Empty;
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                CellStyle normal = stylesheet.CellStyles!.Elements<CellStyle>()
                    .Single(style => style.Name?.Value == "Normal");
                normalFormatId = normal.FormatId!.Value;
                normalFormatXml = stylesheet.CellStyleFormats!.Elements<CellFormat>()
                    .ElementAt((int)normalFormatId).OuterXml;
                stylesheet.CellStyles.Append(new CellStyle { Name = "Alias", FormatId = normalFormatId });
                stylesheet.CellStyles.Count = (uint)stylesheet.CellStyles.Count();
            });
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.DefineNamedStyle("Alias", 1, 1));

            Assert.Contains("shares its base format", exception.Message);
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Stylesheet saved = snapshot.WorkbookPart.WorkbookStylesPart!.Stylesheet!;
                CellStyle[] styles = saved.CellStyles!.Elements<CellStyle>().ToArray();
                Assert.Equal(normalFormatId, styles.Single(style => style.Name?.Value == "Normal").FormatId!.Value);
                Assert.Equal(normalFormatXml, saved.CellStyleFormats!.Elements<CellFormat>()
                    .ElementAt((int)normalFormatId).OuterXml);
                Assert.Equal(normalFormatId, styles.Single(style => style.Name?.Value == "Alias").FormatId!.Value);
            }
            Assert.Empty(document.ValidateDocument());
        }
    }
}
