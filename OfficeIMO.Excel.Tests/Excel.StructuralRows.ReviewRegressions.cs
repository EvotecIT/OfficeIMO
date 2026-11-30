using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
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

                DataValidation validation = Assert.Single(sheet.WorksheetPart.Worksheet.Descendants<DataValidation>());
                ConditionalFormatting conditional = Assert.Single(
                    sheet.WorksheetPart.Worksheet.Elements<ConditionalFormatting>());
                Assert.Equal("B3:B4", validation.SequenceOfReferences!.InnerText);
                Assert.Equal("A3>$A$3", validation.Formula1!.Text);
                Assert.Equal("C3:C4", conditional.SequenceOfReferences!.InnerText);
                Assert.Equal("A3>$A$3", Assert.Single(conditional.Descendants<Formula>()).Text);

                sheet.DeleteRows(3);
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

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(2, 1).SetValue(1);
                sheet.Cell(3, 1).SetValue(2);
                sheet.Cell(4, 2).SetValue(3);
                sheet.Cell(1, 4).SetValue("Key");
                sheet.Cell(1, 5).SetValue("Value");
                sheet.Cell(2, 4).SetValue("A");
                sheet.Cell(2, 5).SetValue(1);
                sheet.Cell(3, 4).SetValue("B");
                sheet.Cell(3, 5).SetValue(2);
                sheet.Cell(4, 4).SetValue("C");
                sheet.Cell(4, 5).SetValue(3);
                sheet.Protect();

                var protectedRange = new ProtectedRange {
                    Name = "Editable",
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2:A3" }
                };
                ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
                sheet.WorksheetPart.Worksheet.InsertAfter(
                    new ProtectedRanges(protectedRange),
                    sheet.WorksheetRoot.GetFirstChild<SheetData>());

                sheet.Range("A1:B4").AutoFilter();
                AutoFilter filter = sheet.WorksheetPart.Worksheet.GetFirstChild<AutoFilter>()!;
                filter.Append(new SortState(
                    new SortCondition { Reference = "A2:A3" }) {
                    Reference = "A2:B3"
                });
                sheet.AddTable(
                    "D1:E4",
                    hasHeader: true,
                    name: "SortedData",
                    OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
                Table table = Assert.Single(sheet.WorksheetPart.TableDefinitionParts).Table;
                table.GetFirstChild<AutoFilter>()!.Append(new SortState(
                    new SortCondition { Reference = "D2:D4" }) {
                    Reference = "D2:E4"
                });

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
                document.Save();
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
            using (var document = ExcelDocument.Create(stream)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Value");
                sheet.Cell(2, 1).SetValue(2);
                sheet.Cell(3, 1).SetValue(1);
                sheet.Range("A1:A3").AutoFilter();
                Worksheet worksheet = sheet.WorksheetPart.Worksheet;
                worksheet.GetFirstChild<AutoFilter>()!.Append(new SortState(
                    new SortCondition { Reference = "A2:A3" }) { Reference = "A2:A3" });

                ExcelMutationImpact ownedSortImpact = Assert.Single(sheet.PlanInsertRows(2).Impacts,
                    impact => impact.Category == "worksheet-range-metadata");
                var payload = new OpenXmlUnknownElement("vendor", "metadata", vendorNamespace);
                payload.Append(new SortState(
                    new SortCondition { Reference = "A2:A3" }) { Reference = "A2:A3" });
                worksheet.Append(new WorksheetExtensionList(new WorksheetExtension(payload) {
                    Uri = "{9024AE22-20E2-4720-A5D1-C2079E88EBF4}"
                }));
                Assert.Equal(ownedSortImpact.ItemCount, Assert.Single(sheet.PlanInsertRows(2).Impacts,
                    impact => impact.Category == "worksheet-range-metadata").ItemCount);

                sheet.InsertRows(2);
                document.Save();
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
            using var source = new MemoryStream();
            using (var document = ExcelDocument.Create(source)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(5, 1).SetValue("Selected");
                Worksheet worksheet = sheet.WorksheetPart.Worksheet;
                worksheet.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
                SheetViews original = worksheet.GetFirstChild<SheetViews>()!;
                var choice = new AlternateContentChoice(new SheetViews(CreateView("A5"))) { Requires = "x14" };
                var fallback = new AlternateContentFallback(new SheetViews(CreateView("B5")));
                original.InsertBeforeSelf(new AlternateContent(choice, fallback));
                original.Remove();
                document.Save();
            }

            using var workbook = ExcelDocument.Load(new MemoryStream(source.ToArray()));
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
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("Data");
            Worksheet summary = document.AddSheet("Summary").WorksheetPart.Worksheet;
            summary.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
            var choiceSource = new DataReference { Sheet = "Data", Reference = "A5:A6" };
            var fallbackSource = new DataReference { Sheet = "Data", Reference = "B5:B6" };
            summary.Append(new AlternateContent(
                new AlternateContentChoice(new DataConsolidate(new DataReferences(choiceSource) { Count = 1U })) { Requires = "x14" },
                new AlternateContentFallback(new DataConsolidate(new DataReferences(fallbackSource) { Count = 1U }))));

            data.InsertRows(5);

            Assert.Equal("A6:A7", choiceSource.Reference!.Value);
            Assert.Equal("B6:B7", fallbackSource.Reference!.Value);

            var sharedChoice = new AlternateContentChoice(new DataReference { Sheet = "Data", Reference = "A6" }) { Requires = "x14" };
            var sharedFallback = new AlternateContentFallback(new DataReference { Sheet = "Data", Reference = "B7" });
            var sharedSources = new DataReferences(new AlternateContent(sharedChoice, sharedFallback)) { Count = 1U };
            Worksheet sharedSummary = document.AddSheet("SharedSummary").WorksheetPart.Worksheet;
            sharedSummary.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
            sharedSummary.Append(new DataConsolidate(sharedSources));

            data.DeleteRows(6);

            Assert.Empty(sharedChoice.Elements<DataReference>());
            Assert.Equal("B6", Assert.Single(sharedFallback.Elements<DataReference>()).Reference!.Value);
            Assert.Null(sharedSources.Count);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void StructuralRows_RemapsSmartTagContainerAndPrunesItOnDeletion(bool alternateContent) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(5, 1).SetValue("Tagged");
            Worksheet worksheet = sheet.WorksheetPart.Worksheet;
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

            Assert.Contains(sheet.PlanInsertRows(5).Impacts, impact => impact.Category == "worksheet-range-metadata");
            sheet.InsertRows(5);

            Assert.Equal("A6", cellTags.GetAttribute("r", string.Empty).Value);
            sheet.DeleteRows(6);
            Assert.DoesNotContain(worksheet.Descendants(), child => child.LocalName == "smartTags");
        }

        [Fact]
        public void StructuralRows_RejectsSmartTagOverflowBeforeMovingRows() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(5, 1).SetValue("Keep");
            Worksheet worksheet = sheet.WorksheetPart.Worksheet;
            const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            string lastCell = $"A{ExcelA1.MaxRows}";
            var tags = new OpenXmlUnknownElement(string.Empty, "smartTags", spreadsheet);
            var cellTags = new OpenXmlUnknownElement(string.Empty, "cellSmartTags", spreadsheet);
            cellTags.SetAttribute(new OpenXmlAttribute("r", string.Empty, lastCell));
            tags.Append(cellTags);
            worksheet.Append(tags);

            Assert.Throws<InvalidOperationException>(() => sheet.PlanInsertRows(5));
            Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(5));
            Assert.Equal(lastCell, cellTags.GetAttribute("r", string.Empty).Value);
            Assert.Equal("Keep", sheet.Cell(5, 1).GetValue<string>());
        }

        [Fact]
        public void StructuralRows_PlanIgnoresVendorSortsAndCountsOwnedSorts() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Value");
            sheet.Cell(2, 1).SetValue(2);
            sheet.Cell(3, 1).SetValue(3);
            sheet.AddTable("A1:A3", hasHeader: true, name: "Results", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            Table table = Assert.Single(sheet.WorksheetPart.TableDefinitionParts).Table;
            var tableVendorSort = new SortState { Reference = "A5:A6" };
            table.Append(new TableExtensionList(new TableExtension(VendorPayload(tableVendorSort)) { Uri = "urn:officeimo:vendor-test" }));
            SortState querySort = AddQueryTableRefreshSortState(document, sheet, "A5:A6");
            QueryTableRefresh refresh = Assert.IsType<QueryTableRefresh>(querySort.Parent);
            querySort.Remove();
            var queryVendorSort = new SortState { Reference = "A5:A6" };
            refresh.Append(new ExtensionList(new Extension(VendorPayload(queryVendorSort)) { Uri = "urn:officeimo:vendor-test" }));

            ExcelRowMutationPlan vendorOnly = sheet.PlanInsertRows(5);

            Assert.DoesNotContain(vendorOnly.Impacts, impact => impact.Category == "tables" || impact.Category == "query-table-sorts");
            refresh.InsertAfter(querySort, refresh.GetFirstChild<QueryTableFields>());
            ExcelRowMutationPlan ownedSort = sheet.PlanInsertRows(5);
            Assert.Contains(ownedSort.Impacts, impact => impact.Category == "query-table-sorts" && impact.ItemCount == 1);
            Assert.Contains(sheet.PlanInsertRows(2).Impacts, impact => impact.Category == "tables" && impact.ItemCount == 1);

            string lastCell = $"A{ExcelA1.MaxRows}";
            tableVendorSort.Reference = lastCell;
            queryVendorSort.Reference = lastCell;
            Assert.Contains(sheet.PlanInsertRows(5).Impacts, impact => impact.Category == "query-table-sorts" && impact.ItemCount == 1);
            sheet.InsertRows(5);
            Assert.Equal(lastCell, tableVendorSort.Reference!.Value);
            Assert.Equal(lastCell, queryVendorSort.Reference!.Value);
            Assert.Equal("A6:A7", querySort.Reference!.Value);

            static OpenXmlUnknownElement VendorPayload(SortState sort) {
                var payload = new OpenXmlUnknownElement("vendor", "metadata", "urn:officeimo:vendor-test");
                payload.Append(sort);
                return payload;
            }
        }

        [Fact]
        public void Test_StructuralRows_PreservesMisplacedSelectionMarkup() {
            const string spreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            using var initial = new MemoryStream();
            using (var document = ExcelDocument.Create(initial)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(5, 1).SetValue("selected");
                Worksheet worksheet = sheet.WorksheetPart.Worksheet;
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
                document.Save();
            }

            using var loaded = ExcelDocument.Load(new MemoryStream(initial.ToArray()));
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
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Header");
            sheet.Cell(2, 1).SetValue("Value");
            sheet.Cell(3, 1).SetValue("Total");
            sheet.SetHyperlink(2, 1, "https://example.org", display: "External");
            Hyperlink hyperlink = Assert.Single(sheet.WorksheetPart.Worksheet.Descendants<Hyperlink>());
            hyperlink.Location = "Data!A2";

            sheet.AddTable(
                "A1:A3",
                hasHeader: true,
                name: "TotalsData",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            Table table = Assert.Single(sheet.WorksheetPart.TableDefinitionParts).Table;
            table.TotalsRowCount = 1U;
            table.TotalsRowShown = false;

            Assert.Throws<InvalidOperationException>(() => sheet.DeleteRows(3));

            table.TotalsRowCount = 0U;
            SheetDimension dimension = sheet.WorksheetPart.Worksheet.GetFirstChild<SheetDimension>()
                ?? sheet.WorksheetPart.Worksheet.InsertAt(new SheetDimension(), 0);
            dimension.Reference = $"A1:A{ExcelA1.MaxRows}";
            sheet.InsertRows(2);

            Assert.Equal("A3", hyperlink.Reference!.Value);
            Assert.Equal("Data!A2", hyperlink.Location!.Value);
            Assert.Equal("External", sheet.Cell(3, 1).GetValue<string>());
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
                Sheet unrelatedSheet = document.WorkbookRoot.Sheets!
                    .Elements<Sheet>()
                    .Single(sheet => sheet.Name?.Value == "Unrelated");
                WorksheetPart unrelatedPart = (WorksheetPart)document.WorkbookPartRoot
                    .GetPartById(unrelatedSheet.Id!);
                Assert.False(unrelatedPart.IsRootElementLoaded);

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                    document["Target"].PlanInsertRows(
                        1,
                        options: new ExcelMutationPlanOptions {
                            MaximumScannedElements = 100,
                            MaximumScannedCharacters = 1024
                        }));

                Assert.Contains("decompressed XML bytes", exception.Message);
                Assert.False(unrelatedPart.IsRootElementLoaded);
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
                WorksheetPart[] unrelatedParts = document.WorkbookRoot.Sheets!
                    .Elements<Sheet>()
                    .Where(sheet => sheet.Name?.Value is "First" or "Second")
                    .Select(sheet => (WorksheetPart)document.WorkbookPartRoot.GetPartById(sheet.Id!))
                    .ToArray();
                Assert.All(unrelatedParts, part => Assert.False(part.IsRootElementLoaded));

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                    document["Target"].PlanInsertRows(
                        1,
                        options: new ExcelMutationPlanOptions {
                            MaximumScannedElements = 1000,
                            MaximumScannedCharacters = 1700
                        }));

                Assert.Contains("decompressed XML bytes", exception.Message);
                Assert.All(unrelatedParts, part => Assert.False(part.IsRootElementLoaded));
            } finally {
                File.Delete(path);
            }
        }
    }
}
