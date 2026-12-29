using DocumentFormat.OpenXml.Office2010.Drawing.Slicer;
using DocumentFormat.OpenXml.Office2013.Drawing.TimeSlicer;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_PivotInteractionViews_CreateRoundTripReuseAndRemoveNativeParts()
        {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.PivotInteractionViews.xlsx");
            using (ExcelDocument created = ExcelDocument.Create())
            {
                created.AddSheet("Dummy");
                ExcelSheet authored = created.AddSheet("Sales");
                authored.Cell(1, 1).Value("Region");
                authored.Cell(1, 2).Value("OrderDate");
                authored.Cell(1, 3).Value("Sales");
                authored.Cell(2, 1).Value("East");
                authored.Cell(2, 2).Value(new DateTime(2026, 1, 2));
                authored.Cell(2, 3).Value(10d);
                authored.Cell(3, 1).Value("West");
                authored.Cell(3, 2).Value(new DateTime(2026, 2, 3));
                authored.Cell(3, 3).Value(20d);
                authored.AddPivotTable("A1:C3", "E2", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
                authored.AddPivotTable("A1:C3", "E10", options: new ExcelPivotTableOptions { Name = "SalesPivot2", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
                using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                    WorkbookPart workbookPart = package.WorkbookPart!;
                    Sheet salesEntry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name!.Value == "Sales");
                    PivotTablePart[] pivotParts = ((WorksheetPart)workbookPart.GetPartById(salesEntry.Id!.Value!)).PivotTableParts
                        .OrderBy(part => part.PivotTableDefinition!.Name!.Value, StringComparer.Ordinal).ToArray();
                    PivotTableCacheDefinitionPart sharedDefinition = pivotParts[0].PivotTableCacheDefinitionPart!;
                    PivotTableCacheDefinitionPart discardedDefinition = pivotParts[1].PivotTableCacheDefinitionPart!;
                    uint sharedCacheId = pivotParts[0].PivotTableDefinition!.CacheId!.Value;
                    uint discardedCacheId = pivotParts[1].PivotTableDefinition!.CacheId!.Value;
                    pivotParts[1].DeletePart(discardedDefinition);
                    pivotParts[1].AddPart(sharedDefinition);
                    pivotParts[1].PivotTableDefinition!.CacheId = sharedCacheId;
                    PivotCache discardedCache = workbookPart.Workbook.PivotCaches!.Elements<PivotCache>().Single(cache => cache.CacheId?.Value == discardedCacheId);
                    discardedCache.Remove();
                    workbookPart.DeletePart(discardedDefinition);
                });
                ExcelSheet data = document.Sheets.Single(sheet => sheet.Name == "Sales");
                ExcelSheet dashboard = document.AddSheet("Dashboard");
                document.RemoveSheet("Dummy");
                ExcelPivotInteractionInfo slicer = document.AddSlicer("SalesPivot", "Region", dashboard.Name, new ExcelSlicerViewOptions { Name = "RegionFilter", Row = 2, Column = 2 });
                ExcelPivotInteractionInfo secondSlicer = document.AddSlicer("SalesPivot2", "Region", dashboard.Name, new ExcelSlicerViewOptions { Name = "RegionFilter2", CacheName = slicer.CacheName, Row = 2, Column = 5 });
                ExcelPivotInteractionInfo timeline = document.AddPivotTimeline("SalesPivot", "OrderDate", dashboard.Name, new ExcelTimelineViewOptions { Name = "OrderTimeline", Row = 16, Column = 2 });
                ExcelPivotInteractionInfo salesSlicer = document.AddSlicer("SalesPivot2", "Sales", dashboard.Name, new ExcelSlicerViewOptions { Name = "SalesFilter", Row = 9, Column = 5 });
                Assert.Equal(slicer.CacheName, secondSlicer.CacheName);
                Assert.NotEqual(slicer.CacheName, salesSlicer.CacheName);
                Assert.Equal(4, document.GetPivotInteractions().Count);
                using (var snapshot = SdkPackageSnapshot.Open(document))
                {
                    WorkbookPart workbookPart = snapshot.WorkbookPart;
                    Assert.Equal(2, workbookPart.SlicerCacheParts.Count());
                    Assert.Equal(2, workbookPart.SlicerCacheParts.Single(part => string.Equals(part.SlicerCacheDefinition!.Name!.Value, slicer.CacheName, StringComparison.OrdinalIgnoreCase)).SlicerCacheDefinition!.SlicerCachePivotTables!.ChildElements.Count);
                    uint stableSalesSheetId = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name!.Value == "Sales").SheetId!.Value;
                    Assert.Equal(2U, stableSalesSheetId);
                    Assert.All(workbookPart.SlicerCacheParts.SelectMany(part => part.SlicerCacheDefinition!.SlicerCachePivotTables!.Elements<X14.SlicerCachePivotTable>()), target => Assert.Equal(stableSalesSheetId, target.TabId!.Value));
                    Assert.All(workbookPart.SlicerCacheParts, part => Assert.Single(workbookPart.Workbook.DefinedNames!.Elements<DefinedName>(),
                        name => name.Name == part.SlicerCacheDefinition!.Name && name.Text == "#N/A" && name.LocalSheetId == null));
                    // Every slicer lists its values, and slicers and timelines name the pivot cache by the id in its extension.
                    PivotTableDefinition firstPivot = workbookPart.WorksheetParts.SelectMany(part => part.PivotTableParts)
                        .Select(part => part.PivotTableDefinition!).Single(pivot => pivot.Name!.Value == "SalesPivot");
                    PivotCacheDefinition pivotCache = workbookPart.PivotTableCacheDefinitionParts.Single().PivotCacheDefinition!;
                    uint cacheId = pivotCache.PivotCacheDefinitionExtensionList!.Descendants<X14.PivotCacheDefinition>().Single().PivotCacheId!.Value;
                    CacheField[] cacheFields = pivotCache.CacheFields!.Elements<CacheField>().ToArray();
                    Assert.All(workbookPart.SlicerCacheParts, part => {
                        X14.TabularSlicerCache tabular = part.SlicerCacheDefinition!.SlicerCacheData!.GetFirstChild<X14.TabularSlicerCache>()!;
                        int field = Array.FindIndex(cacheFields, item => item.Name == part.SlicerCacheDefinition.SourceName);
                        Assert.Equal(cacheId, tabular.PivotCacheId!.Value);
                        Assert.Equal(2, tabular.TabularSlicerCacheItems!.Elements<X14.TabularSlicerCacheItem>().Count(item => item.IsSelected!.Value));
                        Assert.Equal(2, cacheFields[field].SharedItems!.ChildElements.Count);
                    });
                    Assert.NotEmpty(firstPivot.PivotFields!.Elements<PivotField>().ElementAt(1).Items!);
                    // Excel compares extension ids by case and refuses the file, or hides the controls, when a letter differs.
                    Assert.Contains(pivotCache.PivotCacheDefinitionExtensionList.Elements<PivotCacheDefinitionExtension>(), item => item.Uri!.Value == "{725AE2AE-9491-48be-B2B4-4EB974FC3084}");
                    Assert.Equal(new[] { "{7E03D99C-DC04-49d9-9315-930204A7B6E9}", "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" },
                        workbookPart.WorksheetParts.SelectMany(part => part.Worksheet.Descendants<WorksheetExtension>()).Select(item => item.Uri!.Value!).OrderBy(uri => uri, StringComparer.Ordinal));
                    X15.TimelineState state = Assert.Single(workbookPart.TimeLineCacheParts).TimelineCacheDefinition!.TimelineState!;
                    Assert.Equal(cacheId, state.PivotCacheId!.Value);
                    Assert.Null(state.SelectionTimelineRange);
                    Assert.Equal(new DateTime(2026, 1, 1), state.BoundsTimelineRange!.StartDate!.Value);
                    Assert.Equal(new DateTime(2027, 1, 1), state.BoundsTimelineRange.EndDate!.Value);
                }
                Assert.Empty(document.ValidateDocument());
                Assert.Equal(OfficeFeatureSupportLevel.PartiallyEditable, Assert.Single(document.InspectFeatures().FindFeatures("Slicers")).SupportLevel);
                OfficeIMO.Excel.OpenXml.ExcelPartRef workbookRoot = document.WorkbookPartRoot;
                OfficeIMO.Excel.OpenXml.ExcelPartRef originalCache = workbookRoot.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.SlicerCache).First();
                OfficeIMO.Excel.OpenXml.ExcelPartRef dashboardPart = OfficeIMO.Excel.OpenXml.ExcelPartRef.Worksheet(dashboard);
                OfficeIMO.Excel.OpenXml.ExcelPartRef originalViews = dashboardPart.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.Slicers).Single();
                Assert.Throws<InvalidOperationException>(() => dashboard.ApplyTransactionalMutation(_ =>
                {
                    workbookRoot.DeletePart(originalCache);
                    dashboardPart.DeletePart(originalViews);
                    throw new InvalidOperationException("Rollback probe");
                }, new ExcelMutationPlanOptions(), CancellationToken.None));
                Assert.Equal(2, document.SdkSnapshot().WorkbookPart.SlicerCacheParts.Count());
                Assert.Equal(3, dashboard.SdkWorksheetPart().SlicersParts.Single().Slicers!.ChildElements.Count);
                Assert.True(document.RemovePivotInteraction("RegionFilter"));
                Assert.Equal(2, document.SdkSnapshot().WorkbookPart.SlicerCacheParts.Count());
                Assert.True(document.RemovePivotInteraction("RegionFilter2"));
                Assert.Single(document.SdkSnapshot().WorkbookPart.SlicerCacheParts);
                PivotCacheDefinition slicerPivotCache = data.SdkWorksheetPart().PivotTableParts.First().PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
                Assert.Contains(slicerPivotCache.PivotCacheDefinitionExtensionList!.Elements<PivotCacheDefinitionExtension>(), extension => extension.Uri?.Value == "{725AE2AE-9491-48be-B2B4-4EB974FC3084}");
                Assert.True(document.RemovePivotInteraction("SalesFilter"));
                Assert.Empty(document.SdkSnapshot().WorkbookPart.SlicerCacheParts);
                Assert.DoesNotContain(document.SdkSnapshot().WorkbookPart.Workbook.DefinedNames?.Elements<DefinedName>() ?? Enumerable.Empty<DefinedName>(), name => name.Name == salesSlicer.CacheName);
                slicerPivotCache = data.SdkWorksheetPart().PivotTableParts.First().PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
                // The timeline still refers to the pivot cache.
                Assert.Single(slicerPivotCache.PivotCacheDefinitionExtensionList!.Descendants<X14.PivotCacheDefinition>());
                Assert.Single(document.GetPivotInteractions());
                Assert.Equal(timeline.Name, document.GetPivotInteractions()[0].Name);
                Assert.Empty(document.ValidateDocument());
                document.Save(filePath);
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(filePath, false))
            {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Assert.Empty(workbookPart.SlicerCacheParts);
                Assert.Single(workbookPart.TimeLineCacheParts);
                WorksheetPart dashboardPart = workbookPart.WorksheetParts.Single(part => part.Worksheet?.Descendants<X15.TimelineReference>().Any() == true);
                Assert.Empty(dashboardPart.SlicersParts);
                Assert.Single(dashboardPart.TimeLineParts);
                Assert.Single(dashboardPart.DrawingsPart!.WorksheetDrawing!.Descendants<TimeSlicer>());
                Assert.Empty(dashboardPart.DrawingsPart.WorksheetDrawing.Descendants<Slicer>());
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath))
            {
                ExcelPivotInteractionInfo timeline = Assert.Single(document.GetPivotInteractions());
                Assert.Equal(ExcelPivotInteractionCacheKind.Timeline, timeline.Kind);
                Assert.Equal("OrderTimeline", timeline.Name);
                document.RemoveSheet("Sales");
                Assert.Empty(document.GetPivotInteractions());
                Assert.Empty(document.SdkSnapshot().WorkbookPart!.TimeLineCacheParts);
                Assert.Null(document["Dashboard"].SdkWorksheetPart().DrawingsPart);
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_PivotInteractionViews_RejectInvalidBindingsAndPreserveDrawingPlacement()
        {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Sales");
            sheet.Cell(1, 1).Value("Region");
            sheet.Cell(1, 2).Value("Sales");
            sheet.Cell(2, 1).Value("East");
            sheet.Cell(2, 2).Value(10d);
            sheet.AddPivotTable("A1:B2", "D2", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
            var beforeErrors = document.ValidateDocument().ToArray();
            Assert.True(beforeErrors.Length == 0, string.Join(Environment.NewLine, beforeErrors.Select(error => $"{error.Description} at {error.Path ?? error.PartUri}")) + Environment.NewLine + sheet.SdkWorksheetPart().PivotTableParts.Single().PivotTableDefinition!.OuterXml);
            Assert.Throws<ArgumentException>(() => document.AddSlicer("Missing", "Region", "Sales"));
            Assert.Throws<ArgumentException>(() => document.AddPivotTimeline("SalesPivot", "Region", "Sales"));
            Assert.Throws<ArgumentException>(() => document.AddSlicer("SalesPivot", "Region", "Sales", new ExcelSlicerViewOptions { Style = "Unsupported" }));
            Assert.Throws<ArgumentOutOfRangeException>(() => document.AddSlicer("SalesPivot", "Region", "Sales", new ExcelSlicerViewOptions { Column = 16385 }));
            Assert.Throws<ArgumentOutOfRangeException>(() => document.AddSlicer("SalesPivot", "Region", "Sales",
                new ExcelSlicerViewOptions { Width = OfficeIMO.OfficeLength.Emus(9524) }));
            Assert.Throws<ArgumentOutOfRangeException>(() => document.AddPivotTimeline("SalesPivot", "Region", "Sales",
                new ExcelTimelineViewOptions { Height = OfficeIMO.OfficeLength.Zero }));
            Assert.Empty(document.GetPivotInteractions());
            document.AddSlicer("SalesPivot", "Region", "Sales", new ExcelSlicerViewOptions { Name = "RegionFilter", Row = 5, Column = 6 });
            Xdr.OneCellAnchor anchor = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>(), item => item.Descendants<Slicer>().Any());
            Assert.Equal("5", anchor.FromMarker!.ColumnId!.Text);
            Assert.Equal("4", anchor.FromMarker.RowId!.Text);
            sheet.InsertColumns(3, 2);
            anchor = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>(), item => item.Descendants<Slicer>().Any());
            Assert.Equal("7", anchor.FromMarker!.ColumnId!.Text);
            Assert.Equal("4", anchor.FromMarker.RowId!.Text);
            var errors = document.ValidateDocument().ToArray();
            Assert.True(errors.Length == 0, string.Join(Environment.NewLine, errors.Select(error => $"{error.Description} at {error.Path ?? error.PartUri}")));
            document.AddSheet("Keep");
            document.RemoveSheet("Sales");
            Assert.Empty(document.GetPivotInteractions());
            Assert.Empty(document.SdkSnapshot().WorkbookPart!.SlicerCacheParts);
            Assert.Empty(document.ValidateDocument());
        }
    }
}