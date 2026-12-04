using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_RewritesPostfixReferencesWithoutTreatingDefinedNamesAsCells() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(3, 1).SetValue(10);
            sheet.Cell(1, 2).SetFormula("A3%+A3#+XFE1+SUM(XFE1:XFE2)");

            sheet.InsertRows(3);

            Assert.Equal("A4%+A4#+XFE1+SUM(XFE1:XFE2)", sheet.GetFormulaText(1, 2));
        }

        [Fact]
        public void Test_StructuralRows_RebasesAnchoredValidationAndConditionalFormattingFormulas() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.AnchoredFormulas.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(2, 1).SetValue(1);
                sheet.Cell(3, 1).SetValue(2);
                sheet.Range("B2:B3").Validation().CustomFormula("A2>$A$2");
                sheet.Range("C2:C3").ConditionalFormat().Formula("A2>$A$2");

                sheet.InsertRows(2);

                Worksheet saved = sheet.SdkWorksheetPart().Worksheet;
                DataValidation validation = Assert.Single(saved.Descendants<DataValidation>());
                ConditionalFormatting conditional = Assert.Single(saved.Elements<ConditionalFormatting>());
                Assert.Equal("B3:B4", validation.SequenceOfReferences!.InnerText);
                Assert.Equal("A3>$A$3", validation.Formula1!.Text);
                Assert.Equal("C3:C4", conditional.SequenceOfReferences!.InnerText);
                Assert.Equal("A3>$A$3", Assert.Single(conditional.Descendants<Formula>()).Text);

                sheet.DeleteRows(3);
                saved = sheet.SdkWorksheetPart().Worksheet;
                validation = Assert.Single(saved.Descendants<DataValidation>());
                conditional = Assert.Single(saved.Elements<ConditionalFormatting>());
                Assert.Equal("B3", validation.SequenceOfReferences!.InnerText);
                Assert.Equal("A3>#REF!", validation.Formula1!.Text);
                Assert.Equal("C3", conditional.SequenceOfReferences!.InnerText);
                Assert.Equal("A3>#REF!", Assert.Single(conditional.Descendants<Formula>()).Text);
                document.Save();
            }

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false);
            Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
        }

        [Fact]
        public void Test_StructuralRows_RemapsProtectedSortAndDataTableReferences() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.RangeMetadata.xlsx");

            using (var created = ExcelDocument.Create()) {
                ExcelSheet createdSheet = created.AddSheet("Data");
                createdSheet.Cell(2, 1).SetValue(1);
                createdSheet.Cell(3, 1).SetValue(2);
                createdSheet.Cell(4, 2).SetValue(3);
                createdSheet.Cell(1, 4).SetValue("Key");
                createdSheet.Cell(1, 5).SetValue("Value");
                createdSheet.Cell(2, 4).SetValue("A");
                createdSheet.Cell(2, 5).SetValue(1);
                createdSheet.Cell(3, 4).SetValue("B");
                createdSheet.Cell(3, 5).SetValue(2);
                createdSheet.Cell(4, 4).SetValue("C");
                createdSheet.Cell(4, 5).SetValue(3);
                createdSheet.Protect();
                createdSheet.Range("A1:B4").AutoFilter();
                createdSheet.AddTable(
                    "D1:E4",
                    hasHeader: true,
                    name: "SortedData",
                    OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);

                using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                    WorksheetPart part = package.WorkbookPart!.WorksheetParts.Single();
                    Worksheet worksheet = part.Worksheet;
                    var protectedRange = new ProtectedRange {
                        Name = "Editable",
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A3" }
                    };
                    worksheet.InsertAfter(
                        new ProtectedRanges(protectedRange),
                        (OpenXmlElement?)worksheet.GetFirstChild<SheetProtection>() ?? worksheet.GetFirstChild<SheetData>());
                    worksheet.GetFirstChild<AutoFilter>()!.Append(new SortState(
                        new SortCondition { Reference = "A2:A3" }) {
                        Reference = "A2:B3"
                    });
                    Assert.Single(part.TableDefinitionParts).Table.GetFirstChild<AutoFilter>()!.Append(new SortState(
                        new SortCondition { Reference = "D2:D4" }) {
                        Reference = "D2:E4"
                    });
                });
                ExcelSheet sheet = document["Data"];
                ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();

                ExcelGridRow row = grid.Rows.Single(item => item.RowIndex == 2U);
                row.Append(new ExcelGridCell {
                    Reference = "C2",
                    CellFormula = new ExcelGridFormula {
                        FormulaType = ExcelFormulaKind.DataTable,
                        Reference = "C2:C3",
                        R1 = "A3",
                        R2 = "B4"
                    }
                });

                sheet.InsertRows(2);
                document.Save(filePath);
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart part = GetStructuralWorksheetPart(spreadsheet, "Data");
                ProtectedRange protectedRange = Assert.Single(part.Worksheet.Descendants<ProtectedRange>());
                SortState sortState = Assert.Single(part.Worksheet.Descendants<SortState>());
                SortCondition condition = Assert.Single(sortState.Elements<SortCondition>());
                SortState tableSortState = Assert.Single(
                    Assert.Single(part.TableDefinitionParts).Table.Descendants<SortState>());
                SortCondition tableCondition = Assert.Single(tableSortState.Elements<SortCondition>());
                CellFormula dataTable = part.Worksheet.Descendants<CellFormula>()
                    .Single(formula => formula.FormulaType?.Value == CellFormulaValues.DataTable);

                Assert.Equal("A3:A4", protectedRange.SequenceOfReferences!.InnerText);
                Assert.Equal("A3:B4", sortState.Reference!.Value);
                Assert.Equal("A3:A4", condition.Reference!.Value);
                Assert.Equal("D3:E5", tableSortState.Reference!.Value);
                Assert.Equal("D3:D5", tableCondition.Reference!.Value);
                Assert.Equal("C3:C4", dataTable.Reference!.Value);
                Assert.Equal("A4", dataTable.R1!.Value);
                Assert.Equal("B5", dataTable.R2!.Value);
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
            }
        }

        [Fact]
        public void Test_StructuralRows_RemapsWorksheetSortWithoutTouchingExtensionPayload() {
            const string vendorNamespace = "urn:officeimo:sort-payload";
            const string spreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            using var stream = new MemoryStream();
            using (var created = ExcelDocument.Create()) {
                ExcelSheet createdSheet = created.AddSheet("Data");
                createdSheet.Cell(1, 1).SetValue("Value");
                createdSheet.Cell(2, 1).SetValue(2);
                createdSheet.Cell(3, 1).SetValue(1);
                createdSheet.Range("A1:A3").AutoFilter();
                using var sorted = SdkPackageSnapshot.EditAndLoad(created, package =>
                    package.WorkbookPart!.WorksheetParts.Single().Worksheet.GetFirstChild<AutoFilter>()!.Append(new SortState(
                        new SortCondition { Reference = "A2:A3" }) { Reference = "A2:A3" }));

                ExcelMutationImpact ownedSortImpact = Assert.Single(sorted["Data"].PlanInsertRows(2).Impacts,
                    impact => impact.Category == "worksheet-range-metadata");
                using var document = SdkPackageSnapshot.EditAndLoad(sorted, package => {
                    var payload = new OpenXmlUnknownElement("vendor", "metadata", vendorNamespace);
                    payload.Append(new SortState(
                        new SortCondition { Reference = "A2:A3" }) { Reference = "A2:A3" });
                    package.WorkbookPart!.WorksheetParts.Single().Worksheet.Append(new WorksheetExtensionList(new WorksheetExtension(payload) {
                        Uri = "{9024AE22-20E2-4720-A5D1-C2079E88EBF4}"
                    }));
                });
                ExcelSheet sheet = document["Data"];
                Assert.Equal(ownedSortImpact.ItemCount, Assert.Single(sheet.PlanInsertRows(2).Impacts,
                    impact => impact.Category == "worksheet-range-metadata").ItemCount);

                sheet.InsertRows(2);
                document.Save(stream);
            }

            using SpreadsheetDocument reopened = SpreadsheetDocument.Open(new MemoryStream(stream.ToArray()), false);
            Worksheet saved = GetStructuralWorksheetPart(reopened, "Data").Worksheet;
            SortState sortState = saved.GetFirstChild<AutoFilter>()!.GetFirstChild<SortState>()!;
            Assert.Equal("A3:A4", sortState.Reference!.Value);
            Assert.Equal("A3:A4", sortState.GetFirstChild<SortCondition>()!.Reference!.Value);

            WorksheetExtensionList extensions = Assert.IsType<WorksheetExtensionList>(saved.LastChild);
            OpenXmlElement extensionSort = extensions.Descendants()
                .Single(element => element.NamespaceUri == spreadsheetNamespace && element.LocalName == "sortState");
            Assert.Equal(vendorNamespace, extensionSort.Parent!.NamespaceUri);
            Assert.Equal("A2:A3", extensionSort.GetAttribute("ref", string.Empty).Value);
            Assert.Equal("A2:A3", Assert.Single(extensionSort.ChildElements).GetAttribute("ref", string.Empty).Value);
            Assert.Empty(new OpenXmlValidator().Validate(reopened));
        }

        [Fact]
        public void StructuralRows_RemapsSavedViewsInEveryCompatibilityBranch() {
            byte[] source;
            using (var document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(5, 1).SetValue("Selected");
                source = SdkPackageSnapshot.Edit(document, package => {
                    Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                    worksheet.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
                    SheetViews original = worksheet.GetFirstChild<SheetViews>()!;
                    var choice = new AlternateContentChoice(new SheetViews(CreateView("A5"))) { Requires = "x14" };
                    var fallback = new AlternateContentFallback(new SheetViews(CreateView("B5")));
                    original.InsertBeforeSelf(new AlternateContent(choice, fallback));
                    original.Remove();
                });
            }

            using var workbook = ExcelDocument.Load(new MemoryStream(source));
            workbook["Data"].InsertRows(5);
            using var saved = SpreadsheetDocument.Open(new MemoryStream(workbook.ToBytes()), false);
            Worksheet reopened = GetStructuralWorksheetPart(saved, "Data").Worksheet;
            SheetView[] views = reopened.Descendants<SheetView>().ToArray();
            Assert.Collection(views, view => AssertView(view, "A6"), view => AssertView(view, "B6"));

            static SheetView CreateView(string cell) => new SheetView(
                new AlternateContent(new AlternateContentChoice(new Pane { TopLeftCell = cell }) { Requires = "x14" },
                    new AlternateContentFallback(new Pane { TopLeftCell = cell })),
                new AlternateContent(new AlternateContentChoice(CreateSelection(cell)) { Requires = "x14" },
                    new AlternateContentFallback(CreateSelection(cell)))) { WorkbookViewId = 0U, TopLeftCell = cell };

            static Selection CreateSelection(string cell) =>
                new() { ActiveCell = cell, SequenceOfReferences = new ListValue<StringValue> { InnerText = cell } };

            static void AssertView(SheetView view, string expected) {
                Assert.Equal(expected, view.TopLeftCell!.Value);
                Pane[] panes = view.Descendants<Pane>().ToArray();
                Assert.Equal(2, panes.Length);
                Assert.All(panes, pane => Assert.Equal(expected, pane.TopLeftCell!.Value));
                Selection[] selections = view.Descendants<Selection>().ToArray();
                Assert.Equal(2, selections.Length);
                Assert.All(selections, selection => {
                    Assert.Equal(expected, selection.ActiveCell!.Value);
                    Assert.Equal(expected, selection.SequenceOfReferences!.InnerText);
                });
            }
        }

        [Fact]
        public void StructuralRows_RemapsConsolidationSourcesInEveryCompatibilityBranch() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            created.AddSheet("Summary");
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Worksheet summary = StructuralReviewWorksheet(package, "Summary");
                summary.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
                summary.Append(new AlternateContent(
                    new AlternateContentChoice(new DataConsolidate(new DataReferences(new DataReference { Sheet = "Data", Reference = "A5:A6" }) { Count = 1U })) { Requires = "x14" },
                    new AlternateContentFallback(new DataConsolidate(new DataReferences(new DataReference { Sheet = "Data", Reference = "B5:B6" }) { Count = 1U }))));
            });

            document["Data"].InsertRows(5);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Worksheet summary = snapshot.Worksheet("Summary").Worksheet;
                Assert.Equal("A6:A7", Assert.Single(BranchDataReferences(summary, "Choice")).GetAttribute("ref", string.Empty).Value);
                Assert.Equal("B6:B7", Assert.Single(BranchDataReferences(summary, "Fallback")).GetAttribute("ref", string.Empty).Value);
            }

            document.AddSheet("SharedSummary");
            using var shared = SdkPackageSnapshot.EditAndLoad(document, package => {
                var sharedChoice = new AlternateContentChoice(new DataReference { Sheet = "Data", Reference = "A6" }) { Requires = "x14" };
                var sharedFallback = new AlternateContentFallback(new DataReference { Sheet = "Data", Reference = "B7" });
                var sharedSources = new DataReferences(new AlternateContent(sharedChoice, sharedFallback)) { Count = 1U };
                Worksheet sharedSummary = StructuralReviewWorksheet(package, "SharedSummary");
                sharedSummary.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
                sharedSummary.Append(new DataConsolidate(sharedSources));
            });

            shared["Data"].DeleteRows(6);

            using (var snapshot = SdkPackageSnapshot.Open(shared)) {
                Worksheet sharedSummary = snapshot.Worksheet("SharedSummary").Worksheet;
                Assert.Empty(BranchDataReferences(sharedSummary, "Choice"));
                Assert.Equal("B6", Assert.Single(BranchDataReferences(sharedSummary, "Fallback")).GetAttribute("ref", string.Empty).Value);
                OpenXmlElement sharedSources = sharedSummary.Descendants().Single(element => element.LocalName == "dataRefs");
                Assert.DoesNotContain(sharedSources.GetAttributes(), attribute => attribute.LocalName == "count");
            }
        }

        private static OpenXmlElement[] BranchDataReferences(Worksheet worksheet, string branch) =>
            worksheet.Descendants()
                .Single(element => element.LocalName == branch && element.NamespaceUri == "http://schemas.openxmlformats.org/markup-compatibility/2006")
                .Descendants()
                .Where(element => element.LocalName == "dataRef")
                .ToArray();

        private static Worksheet StructuralReviewWorksheet(SpreadsheetDocument package, string sheetName) {
            WorkbookPart workbookPart = package.WorkbookPart!;
            Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == sheetName);
            return ((WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!)).Worksheet;
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void StructuralRows_RemapsSmartTagContainerAndPrunesItOnDeletion(bool alternateContent) {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(5, 1).SetValue("Tagged");
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                var tags = new OpenXmlUnknownElement(string.Empty, "smartTags", spreadsheet);
                var cellTags = new OpenXmlUnknownElement(string.Empty, "cellSmartTags", spreadsheet);
                cellTags.SetAttribute(new OpenXmlAttribute("r", string.Empty, "A5"));
                var tag = new OpenXmlUnknownElement(string.Empty, "cellSmartTag", spreadsheet);
                tag.SetAttribute(new OpenXmlAttribute("type", string.Empty, "0"));
                cellTags.Append(tag);
                tags.Append(cellTags);
                if (alternateContent) {
                    worksheet.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
                    worksheet.Append(new AlternateContent(
                        new AlternateContentChoice(tags) { Requires = "x14" },
                        new AlternateContentFallback()));
                } else {
                    worksheet.Append(tags);
                }
            });
            ExcelSheet sheet = document["Data"];

            Assert.Contains(sheet.PlanInsertRows(5).Impacts, impact => impact.Category == "worksheet-range-metadata");
            sheet.InsertRows(5);

            Assert.Equal("A6", SavedCellSmartTagsReference(sheet));
            sheet.DeleteRows(6);
            Assert.DoesNotContain(sheet.SdkWorksheetPart().Worksheet.Descendants(), child => child.LocalName == "smartTags");
        }

        [Fact]
        public void StructuralRows_RejectsSmartTagOverflowBeforeMovingRows() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(5, 1).SetValue("Keep");
            string lastCell = $"A{ExcelA1.MaxRows}";
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                var tags = new OpenXmlUnknownElement(string.Empty, "smartTags", spreadsheet);
                var cellTags = new OpenXmlUnknownElement(string.Empty, "cellSmartTags", spreadsheet);
                cellTags.SetAttribute(new OpenXmlAttribute("r", string.Empty, lastCell));
                tags.Append(cellTags);
                package.WorkbookPart!.WorksheetParts.Single().Worksheet.Append(tags);
            });
            ExcelSheet sheet = document["Data"];

            Assert.Throws<InvalidOperationException>(() => sheet.PlanInsertRows(5));
            Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(5));
            Assert.Equal(lastCell, SavedCellSmartTagsReference(sheet));
            Assert.Equal("Keep", sheet.Cell(5, 1).GetValue<string>());
        }

        private static string? SavedCellSmartTagsReference(ExcelSheet sheet) =>
            sheet.SdkWorksheetPart().Worksheet.Descendants()
                .Single(element => element.LocalName == "cellSmartTags")
                .GetAttribute("r", string.Empty).Value;

        [Fact]
        public void StructuralRows_PlanIgnoresVendorSortsAndCountsOwnedSorts() {
            const string vendorNamespace = "urn:officeimo:vendor-test";
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet createdSheet = created.AddSheet("Data");
            createdSheet.Cell(1, 1).SetValue("Value");
            createdSheet.Cell(2, 1).SetValue(2);
            createdSheet.Cell(3, 1).SetValue(3);
            createdSheet.AddTable("A1:A3", hasHeader: true, name: "Results", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);

            using (var vendorOnlyDocument = LoadState(ownedQuerySort: false, "A5:A6")) {
                ExcelRowMutationPlan vendorOnly = vendorOnlyDocument["Data"].PlanInsertRows(5);
                Assert.DoesNotContain(vendorOnly.Impacts, impact => impact.Category == "tables" || impact.Category == "query-table-sorts");
            }

            using (var ownedDocument = LoadState(ownedQuerySort: true, "A5:A6")) {
                ExcelSheet ownedSheet = ownedDocument["Data"];
                ExcelRowMutationPlan ownedSort = ownedSheet.PlanInsertRows(5);
                Assert.Contains(ownedSort.Impacts, impact => impact.Category == "query-table-sorts" && impact.ItemCount == 1);
                Assert.Contains(ownedSheet.PlanInsertRows(2).Impacts, impact => impact.Category == "tables" && impact.ItemCount == 1);
            }

            string lastCell = $"A{ExcelA1.MaxRows}";
            using var document = LoadState(ownedQuerySort: true, lastCell);
            ExcelSheet sheet = document["Data"];
            Assert.Contains(sheet.PlanInsertRows(5).Impacts, impact => impact.Category == "query-table-sorts" && impact.ItemCount == 1);
            sheet.InsertRows(5);
            WorksheetPart saved = sheet.SdkWorksheetPart();
            Assert.Equal(lastCell, VendorSortReference(Assert.Single(saved.TableDefinitionParts).Table));
            QueryTable queryTable = Assert.Single(saved.QueryTableParts).QueryTable!;
            Assert.Equal(lastCell, VendorSortReference(queryTable));
            Assert.Equal("A6:A7", queryTable.QueryTableRefresh!.GetFirstChild<SortState>()!.Reference!.Value);

            ExcelDocument LoadState(bool ownedQuerySort, string vendorReference) => SdkPackageSnapshot.EditAndLoad(created, package => {
                WorksheetPart part = package.WorkbookPart!.WorksheetParts.Single();
                Table table = Assert.Single(part.TableDefinitionParts).Table;
                table.Append(new TableExtensionList(new TableExtension(VendorPayload(new SortState { Reference = vendorReference })) { Uri = vendorNamespace }));
                ConnectionsPart connectionsPart = package.WorkbookPart.AddNewPart<ConnectionsPart>();
                connectionsPart.Connections = new Connections(new Connection {
                    Id = 1U,
                    Name = "Query",
                    Type = 5U,
                    RefreshedVersion = 7
                });
                var refresh = new QueryTableRefresh(new QueryTableFields { Count = 0U }) {
                    MinimumVersion = (byte)0,
                    NextId = 1U
                };
                if (ownedQuerySort) {
                    refresh.Append(new SortState(new SortCondition { Reference = "A5:A6" }) { Reference = "A5:A6" });
                }
                refresh.Append(new ExtensionList(new Extension(VendorPayload(new SortState { Reference = vendorReference })) { Uri = vendorNamespace }));
                QueryTablePart queryPart = part.AddNewPart<QueryTablePart>();
                queryPart.QueryTable = new QueryTable(refresh) {
                    Name = "Query",
                    ConnectionId = 1U
                };
            });

            static OpenXmlUnknownElement VendorPayload(SortState sort) {
                var payload = new OpenXmlUnknownElement("vendor", "metadata", vendorNamespace);
                payload.Append(sort);
                return payload;
            }

            static string? VendorSortReference(OpenXmlElement root) =>
                root.Descendants()
                    .Single(element => element.LocalName == "sortState" && element.Parent?.NamespaceUri == vendorNamespace)
                    .GetAttribute("ref", string.Empty).Value;
        }

        [Fact]
        public void Test_StructuralRows_PreservesMisplacedSelectionMarkup() {
            const string spreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            byte[] initial;
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Data").Cell(5, 1).SetValue("selected");
                initial = SdkPackageSnapshot.Edit(document, package => {
                    Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                    SheetView view = worksheet.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!;
                    view.RemoveAllChildren<Selection>();
                    view.Append(new Selection {
                        ActiveCell = "A5",
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "A5" }
                    });

                    SheetProperties properties = worksheet.GetFirstChild<SheetProperties>()
                        ?? worksheet.PrependChild(new SheetProperties());
                    var unknown = new OpenXmlUnknownElement(string.Empty, "selection", spreadsheetNamespace);
                    unknown.SetAttribute(new OpenXmlAttribute("activeCell", string.Empty, "A5"));
                    unknown.SetAttribute(new OpenXmlAttribute("sqref", string.Empty, "A5"));
                    properties.Append(unknown);
                });
            }

            using var loaded = ExcelDocument.Load(new MemoryStream(initial));
            Assert.Single(loaded.Sheets).InsertRows(5);
            using SpreadsheetDocument reopened = SpreadsheetDocument.Open(new MemoryStream(loaded.ToBytes()), false);
            Worksheet saved = GetStructuralWorksheetPart(reopened, "Data").Worksheet;
            Selection selection = saved.GetFirstChild<SheetViews>()!.GetFirstChild<SheetView>()!.GetFirstChild<Selection>()!;
            Assert.Equal("A6", selection.ActiveCell!.Value);
            Assert.Equal("A6", selection.SequenceOfReferences!.InnerText);
            OpenXmlElement unknownSelection = saved.GetFirstChild<SheetProperties>()!.ChildElements
                .Single(element => element.NamespaceUri == spreadsheetNamespace && element.LocalName == "selection");
            Assert.Equal("A5", unknownSelection.GetAttribute("activeCell", string.Empty).Value);
            Assert.Equal("A5", unknownSelection.GetAttribute("sqref", string.Empty).Value);
        }

        [Fact]
        public void Test_StructuralRows_PreservesExternalLinkLocationsAndHonorsOwnedRowMetadata() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet createdSheet = created.AddSheet("Data");
            createdSheet.Cell(1, 1).SetValue("Header");
            createdSheet.Cell(2, 1).SetValue("Value");
            createdSheet.Cell(3, 1).SetValue("Total");
            createdSheet.SetHyperlink(2, 1, "https://example.org", display: "External");
            createdSheet.AddTable(
                "A1:A3",
                hasHeader: true,
                name: "TotalsData",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);

            using (var totals = LoadState(totalsRowCount: 1U, fullDimension: false)) {
                Assert.Throws<InvalidOperationException>(() => totals["Data"].DeleteRows(3));
            }

            using var document = LoadState(totalsRowCount: 0U, fullDimension: true);
            ExcelSheet sheet = document["Data"];
            sheet.InsertRows(2);

            Hyperlink hyperlink = Assert.Single(sheet.SdkWorksheetPart().Worksheet.Descendants<Hyperlink>());
            Assert.Equal("A3", hyperlink.Reference!.Value);
            Assert.Equal("Data!A2", hyperlink.Location!.Value);
            Assert.Equal("External", sheet.Cell(3, 1).GetValue<string>());

            ExcelDocument LoadState(uint totalsRowCount, bool fullDimension) => SdkPackageSnapshot.EditAndLoad(created, package => {
                WorksheetPart part = package.WorkbookPart!.WorksheetParts.Single();
                Assert.Single(part.Worksheet.Descendants<Hyperlink>()).Location = "Data!A2";
                Table table = Assert.Single(part.TableDefinitionParts).Table;
                table.TotalsRowCount = totalsRowCount;
                table.TotalsRowShown = false;
                if (fullDimension) {
                    SheetDimension dimension = part.Worksheet.GetFirstChild<SheetDimension>()
                        ?? part.Worksheet.InsertAfter(new SheetDimension(), part.Worksheet.GetFirstChild<SheetProperties>());
                    dimension.Reference = $"A1:A{ExcelA1.MaxRows}";
                }
            });
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanBoundsLazyWorksheetCharacterScan() {
            string path = Path.Combine(
                Path.GetTempPath(),
                $"OfficeIMO.Excel.MutationCharacterBudget.{Guid.NewGuid():N}.xlsx");
            try {
                using (var source = ExcelDocument.Create(path)) {
                    source.AddSheet("Target").Cell(1, 1).SetValue("Value");
                    ExcelSheet unrelated = source.AddSheet("Unrelated");
                    unrelated.Cell(1, 1).SetValue("placeholder");
                    ExcelGridCell cell = Assert.Single(
                        ExcelWorksheetScan.Cells(unrelated.GetOrCreateSheetData()));
                    cell.ValueType = ExcelCellValueType.InlineString;
                    cell.ValueText = null;
                    cell.InlineString = ExcelGridMarkup.Parse(new InlineString(new Text(new string('x', 4096))).OuterXml);
                    source.Save();
                }

                using var document = ExcelDocument.Load(path);
                ExcelPartRef unrelatedPart = UnloadedWorksheetPart(document, "Unrelated");
                Assert.False(unrelatedPart.IsRootLoaded);

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                    document["Target"].PlanInsertRows(
                        1,
                        options: new ExcelMutationPlanOptions {
                            MaximumScannedElements = 100,
                            MaximumScannedCharacters = 1024
                        }));

                Assert.Contains("decompressed XML bytes", exception.Message);
                Assert.False(unrelatedPart.IsRootLoaded);
            } finally {
                File.Delete(path);
            }
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanBoundsAggregateLazyXmlCharacters() {
            string path = Path.Combine(
                Path.GetTempPath(),
                $"OfficeIMO.Excel.AggregateMutationCharacterBudget.{Guid.NewGuid():N}.xlsx");
            try {
                using (var source = ExcelDocument.Create(path)) {
                    source.AddSheet("Target").Cell(1, 1).SetValue("Value");
                    foreach (string name in new[] { "First", "Second" }) {
                        ExcelSheet unrelated = source.AddSheet(name);
                        unrelated.Cell(1, 1).SetValue("placeholder");
                        ExcelGridCell cell = Assert.Single(
                            ExcelWorksheetScan.Cells(unrelated.GetOrCreateSheetData()));
                        cell.ValueType = ExcelCellValueType.InlineString;
                        cell.ValueText = null;
                        cell.InlineString = ExcelGridMarkup.Parse(new InlineString(new Text(new string('x', 900))).OuterXml);
                    }
                    source.Save();
                }

                using var document = ExcelDocument.Load(path);
                ExcelPartRef[] unrelatedParts = new[] { "First", "Second" }
                    .Select(name => UnloadedWorksheetPart(document, name))
                    .ToArray();
                Assert.All(unrelatedParts, part => Assert.False(part.IsRootLoaded));

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                    document["Target"].PlanInsertRows(
                        1,
                        options: new ExcelMutationPlanOptions {
                            MaximumScannedElements = 1000,
                            MaximumScannedCharacters = 1700
                        }));

                Assert.Contains("decompressed XML bytes", exception.Message);
                Assert.All(unrelatedParts, part => Assert.False(part.IsRootLoaded));
            } finally {
                File.Delete(path);
            }
        }

        /// <summary>Finds a worksheet part through the workbook's sheet list without opening the worksheet.</summary>
        private static ExcelPartRef UnloadedWorksheetPart(ExcelDocument document, string sheetName) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode sheet in document.WorkbookRoot.Child(ns, "sheets").Children(ns, "sheet")) {
                if (sheet.Attribute("name") == sheetName) {
                    return document.WorkbookPartRoot.GetPartById(sheet.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                }
            }
            throw new InvalidOperationException("Sheet " + sheetName + " was not found.");
        }
    }
}
