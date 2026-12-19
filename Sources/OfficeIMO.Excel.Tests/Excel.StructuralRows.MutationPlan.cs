using System.Data;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Threaded = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_MutationPlanIsNonMutatingAndAppliesOnce() {
            using var document = ExcelDocument.Create();
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet summary = document.AddSheet("Summary");
            data.Cell(1, 1).Value("Header");
            data.Cell(2, 1).Value(10);
            data.Cell(3, 1).Value(20);
            data.Cell(1, 3).Formula("SUM(A2:A3)");
            summary.Cell(1, 1).Formula("'Data'!A3");
            document.SetNamedRange("DataRows", "'Data'!A2:A3", save: false);

            ExcelRowMutationPlan plan = data.PlanInsertRows(2);

            Assert.False(plan.IsConsumed);
            Assert.Equal(ExcelRowMutationKind.Insert, plan.Kind);
            Assert.Equal("Data", plan.SheetName);
            Assert.Equal(2, plan.FirstRow);
            Assert.Equal(1, plan.Count);
            Assert.True(plan.RequiresFullRecalculation);
            Assert.True(plan.ScannedElements > 0);
            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "worksheet-cells" && impact.ItemCount == 2);
            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "formula-references" && impact.ItemCount >= 2);
            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "defined-names" && impact.ItemCount == 1);
            Assert.Equal(10, data.Cell(2, 1).GetValue<int>());

            plan.Apply();

            Assert.True(plan.IsApplied);
            Assert.True(plan.IsConsumed);
            Assert.True(data.Cell(2, 1).GetValue().IsBlank);
            Assert.Equal(10, data.Cell(3, 1).GetValue<int>());
            Assert.Equal("SUM(A3:A4)", data.GetFormulaText(1, 3));
            Assert.Equal("'Data'!A4", summary.GetFormulaText(1, 1));
            Assert.Throws<InvalidOperationException>(() => plan.Apply());
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanHonorsInspectionBudgetWithoutMutation() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= 10; row++) {
                sheet.Cell(row, 1).Value(row);
            }

            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                sheet.PlanDeleteRows(
                    2,
                    options: new ExcelMutationPlanOptions { MaxScannedElements = 3 }));

            Assert.Contains("exceeded its limit", exception.Message, StringComparison.Ordinal);
            Assert.Equal(2, sheet.Cell(2, 1).GetValue<int>());
            Assert.Equal(10, sheet.Cell(10, 1).GetValue<int>());
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanRejectsUnloadedLargeSheetBeforeMaterializingItsDom() {
            string path = Path.Combine(
                Path.GetTempPath(),
                $"OfficeIMO.Excel.MutationBudget.{Guid.NewGuid():N}.xlsx");
            try {
                using (var source = ExcelDocument.Create(path)) {
                    ExcelSheet target = source.AddSheet("Target");
                    target.Cell(1, 1).Value("Value");
                    ExcelSheet unrelated = source.AddSheet("Unrelated");
                    for (int row = 1; row <= 100; row++) {
                        unrelated.Cell(row, 1).Value(row);
                    }
                    source.Save();
                }

                using var document = ExcelDocument.Load(path);
                string? unrelatedId = document["Unrelated"].SheetEntryMarkup
                    .Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "id");
                OfficeIMO.Excel.OpenXml.ExcelPartRef unrelatedPart = document.WorkbookPartRoot.GetPartById(unrelatedId);
                Assert.True(unrelatedPart.Exists);
                Assert.False(unrelatedPart.IsRootLoaded);

                OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                    document["Target"].PlanInsertRows(
                        1,
                        options: new ExcelMutationPlanOptions { MaxScannedElements = 50 }));

                Assert.Contains("exceeded its limit", exception.Message, StringComparison.Ordinal);
                Assert.False(unrelatedPart.IsRootLoaded);
            } finally {
                File.Delete(path);
            }
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanRejectsDeferredWritesWithoutMaterializing() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            var table = new DataTable("Rows");
            table.Columns.Add("Name", typeof(string));
            table.Columns.Add("Score", typeof(int));
            table.Rows.Add("North", 10);
            table.Rows.Add("South", 20);
            sheet.WriteData(table);
            Assert.True(document.HasDeferredDirectDataSetImport);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.PlanInsertRows(2));

            Assert.Contains("pending deferred", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.True(document.HasDeferredDirectDataSetImport);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanBudgetsCommentVmlBeforeMaterializingIt() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 1).Value("Commented");
            sheet.AddComment(2, 1, "Review", author: "Tester");
            int baseline = sheet.PlanInsertRows(2).ScannedElements;

            OfficeIMO.Excel.OpenXml.ExcelPartRef vmlPart = Assert.Single(sheet.WorksheetPart.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.VmlDrawing));
            XDocument vml;
            using (Stream source = vmlPart.OpenRead()) {
                vml = XDocument.Load(source);
            }
            XNamespace vmlNamespace = "urn:schemas-microsoft-com:vml";
            for (int index = 0; index < 1_000; index++) {
                vml.Root!.Add(
                    new XElement(
                        vmlNamespace + "shape",
                        new XAttribute("id", $"_budget_shape_{index}")));
            }
            using (var destination = new MemoryStream()) {
                vml.Save(destination);
                vmlPart.Feed(destination.ToArray());
            }

            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                sheet.PlanInsertRows(
                    2,
                    options: new ExcelMutationPlanOptions {
                        MaxScannedElements = baseline + 20
                    }));

            Assert.Contains("exceeded its limit", exception.Message, StringComparison.Ordinal);
            Assert.Equal("Commented", sheet.Cell(2, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanAppliesCharacterBudgetToUnloadedVml() {
            string path = Path.Combine(
                Path.GetTempPath(),
                $"OfficeIMO.Excel.MutationVmlCharacterBudget.{Guid.NewGuid():N}.xlsx");
            try {
                using (var source = ExcelDocument.Create(path)) {
                    ExcelSheet sourceSheet = source.AddSheet("Data");
                    sourceSheet.Cell(2, 1).Value("Commented");
                    sourceSheet.AddComment(2, 1, "Review", author: "Tester");
                    source.Save();
                }

                using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                    VmlDrawingPart vmlPart = Assert.Single(
                        package.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts);
                    XDocument vml;
                    using (Stream source = vmlPart.GetStream()) {
                        vml = XDocument.Load(source);
                    }
                    vml.Root!.SetAttributeValue(
                        "data-mutation-budget-padding",
                        new string('x', 100_000));
                    using Stream destination = vmlPart.GetStream(FileMode.Create, FileAccess.Write);
                    vml.Save(destination);
                }

                using var document = ExcelDocument.Load(path);
                ExcelSheet sheet = document["Data"];
                OfficeIMO.Excel.OpenXml.ExcelPartRef unloadedVmlPart = Assert.Single(sheet.WorksheetPart.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.VmlDrawing));
                Assert.False(unloadedVmlPart.IsRootLoaded);

                OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                    sheet.PlanInsertRows(
                        2,
                        options: new ExcelMutationPlanOptions {
                            MaxScannedElements = 10_000,
                            MaxScannedCharacters = 64_000
                        }));

                Assert.Contains("decompressed XML bytes", exception.Message, StringComparison.Ordinal);
                Assert.False(unloadedVmlPart.IsRootLoaded);
                Assert.Equal("Commented", sheet.Cell(2, 1).GetValue<string>());
            } finally {
                File.Delete(path);
            }
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanPreservesPendingDirectCellBuffer() {
            using var document = ExcelDocument.Create(new MemoryStream());
            // The cell buffer serves the model, which a new workbook opens on first use.
            document.OpenDeferredPackage("cell buffer test");
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(2, 1).Value(2);
            sheet.Cell(3, 1).Value(3);
            Assert.True(document.HasPendingDirectCellValues);

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(2);

            Assert.True(document.HasPendingDirectCellValues);
            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "worksheet-cells" && impact.ItemCount == 2);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanBudgetsMalformedSheetEntriesBeforeRelationshipLookup() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", (workbookPart, _) => {
                Sheets sheets = Assert.IsType<Sheets>(workbookPart.Workbook.Sheets);
                for (uint index = 0; index < 10; index++) {
                    sheets.Append(new Sheet {
                        Name = "Malformed" + index,
                        SheetId = 100U + index
                    });
                }
            });
            ExcelSheet sheet = document.GetSheet("Data");

            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                sheet.PlanDeleteRows(
                    1,
                    options: new ExcelMutationPlanOptions { MaxScannedElements = 5 }));

            Assert.Contains("exceeded its limit", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanRevalidatesBeforeApply() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(2, 1).Value(2);
            sheet.Cell(3, 1).Value(3);
            ExcelRowMutationPlan plan = sheet.PlanInsertRows(2);
            sheet.SetArrayFormula("B1:B3", "A1:A3*2");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => plan.Apply());

            Assert.Contains("array formula", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.False(plan.IsApplied);
            Assert.True(plan.IsConsumed);
            Assert.Equal(2, sheet.Cell(2, 1).GetValue<int>());
            InvalidOperationException retry = Assert.Throws<InvalidOperationException>(() => plan.Apply());
            Assert.Contains("previous attempt failed", retry.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanRespectsDefinedNameScope() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            created.AddSheet("Other");
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", (workbookPart, _) => {
                var globalName = new DefinedName("'Data'!$A$5:$B$7") {
                    Name = "DataRows"
                };
                var otherLocalName = new DefinedName("$A$2:$B$3") {
                    Name = "OtherRows",
                    LocalSheetId = 1U
                };
                workbookPart.Workbook.DefinedNames = new DefinedNames(
                    globalName,
                    otherLocalName);
            });
            ExcelSheet data = document.GetSheet("Data");

            ExcelRowMutationPlan plan = data.PlanDeleteRows(2);

            ExcelMutationImpact names = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "defined-names");
            Assert.Equal(1, names.ItemCount);
            DefinedNames savedNames = document.SdkWorkbookPart().Workbook.DefinedNames!;
            Assert.Equal("'Data'!$A$5:$B$7", savedNames.Elements<DefinedName>().Single(name => name.Name == "DataRows").Text);
            Assert.Equal("$A$2:$B$3", savedNames.Elements<DefinedName>().Single(name => name.Name == "OtherRows").Text);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanUsesImplicitCellCoordinates() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = created.AddSheet("Data");
            source.Cell(1, 1).Value("Header");
            source.Cell(2, 1).Value(10);
            source.Cell(3, 1).Value(20);
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet => {
                foreach (Row row in worksheet.Descendants<Row>()) {
                    row.RowIndex = null;
                    foreach (Cell cell in row.Elements<Cell>()) {
                        cell.CellReference = null;
                    }
                }
            });
            ExcelSheet sheet = document.GetSheet("Data");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(2);

            ExcelMutationImpact cells = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "worksheet-cells");
            Assert.Equal(2, cells.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanResolvesSharedFormulaFollowers() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 1).Value(1);
            sheet.Cell(3, 1).Value(2);
            AppendSharedFormulaGroup(sheet, sharedIndex: 41U, anchorReference: "B2:B3");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(2);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(2, formulas.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanUsesPendingFormulaAsAuthoritative() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Formula("A2");
            Assert.True(document.HasPendingDirectCellValues);

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(2);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(1, formulas.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesThreadedComments() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(3, 1).Value("Value");
            sheet.AddThreadedComment("A3", "Review");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(2);

            ExcelMutationImpact comments = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "comments");
            Assert.Equal(1, comments.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesRepliesRemovedWithDeletedParent() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelThreadedCommentResult parent =
                sheet.AddThreadedComment("A3", "Parent");
            sheet.ReplyToThreadedComment(parent.Id, "Reply");

            ExcelRowMutationPlan plan = sheet.PlanDeleteRows(3);

            ExcelMutationImpact comments = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "comments");
            Assert.Equal(2, comments.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanTraversesReverseOrderedThreadedCommentChain() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            OfficeIMO.Excel.OpenXml.ExcelPartRef threadedPart =
                sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.ThreadedComments);
            var threadedComments = new Threaded.ThreadedComments();
            const int commentCount = 128;
            string[] ids = Enumerable.Range(0, commentCount)
                .Select(index => $"{{00000000-0000-0000-0000-{index:D12}}}")
                .ToArray();
            for (int index = commentCount - 1; index >= 0; index--) {
                var comment = new Threaded.ThreadedComment(
                    new Threaded.ThreadedCommentText($"Comment {index}")) {
                    Id = ids[index],
                    Ref = index == 0 ? "A3" : null,
                    ParentId = index == 0 ? null : ids[index - 1]
                };
                threadedComments.Append(comment);
            }
            threadedPart.Feed(System.Text.Encoding.UTF8.GetBytes(threadedComments.OuterXml));

            ExcelRowMutationPlan plan = sheet.PlanDeleteRows(3);

            ExcelMutationImpact comments = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "comments");
            Assert.Equal(commentCount, comments.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanBudgetsThreadedCommentsBeforeCollectingThem() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            OfficeIMO.Excel.OpenXml.ExcelPartRef threadedPart =
                sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.ThreadedComments);
            var threadedComments = new Threaded.ThreadedComments();
            for (int index = 0; index < 128; index++) {
                threadedComments.Append(new Threaded.ThreadedComment(
                    new Threaded.ThreadedCommentText($"Comment {index}")) {
                    Id = $"{{00000000-0000-0000-0000-{index:D12}}}",
                    Ref = "A3"
                });
            }
            threadedPart.Feed(System.Text.Encoding.UTF8.GetBytes(threadedComments.OuterXml));

            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                sheet.PlanDeleteRows(
                    3,
                    options: new ExcelMutationPlanOptions {
                        MaxScannedElements = 64
                    }));

            Assert.Contains("exceeded its limit", exception.Message, StringComparison.Ordinal);
            Assert.Equal(128, Assert.Single(sheet.SdkWorksheetPart().WorksheetThreadedCommentsParts)
                .ThreadedComments!.Elements<Threaded.ThreadedComment>().Count());
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesChartsHostedOnOtherSheets() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = created.AddSheet("Data");
            ExcelSheet authored = created.AddSheet("Summary");
            source.Cell(5, 1).Value(10);
            source.Cell(6, 1).Value(20);
            authored.Cell(1, 1).Value("Label");
            authored.Cell(1, 2).Value("Value");
            authored.Cell(2, 1).Value("One");
            authored.Cell(2, 2).Value(1);
            authored.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Summary", worksheet => {
                ChartPart chartPart = Assert.Single(worksheet.WorksheetPart!.DrawingsPart!.ChartParts);
                C.Formula formula = chartPart.ChartSpace.Descendants<C.Formula>().First();
                formula.Text = "Data!A5:A6";
                chartPart.ChartSpace.Save();
            });
            ExcelSheet data = document.GetSheet("Data");

            ExcelRowMutationPlan plan = data.PlanInsertRows(5);

            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "formula-references" && impact.ItemCount >= 1);
            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "drawings" && impact.ItemCount >= 1);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesPivotSourcesHostedOnOtherSheets() {
            using var created = ExcelDocument.Create(new MemoryStream());
            CreatePivotSheet(created);
            created.AddSheet("Summary");
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", (workbookPart, worksheet) => {
                WorksheetPart dataPart = worksheet.WorksheetPart!;
                PivotTablePart pivotPart = Assert.Single(dataPart.PivotTableParts);
                Sheet summaryEntry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == "Summary");
                ((WorksheetPart)workbookPart.GetPartById(summaryEntry.Id!.Value!)).AddPart(pivotPart);
                dataPart.DeletePart(pivotPart);
            });
            ExcelSheet data = document.GetSheet("Data");

            ExcelRowMutationPlan plan = data.PlanInsertRows(2);

            ExcelMutationImpact pivots = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "pivots");
            Assert.True(pivots.ItemCount >= 1);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanBudgetsEveryPivotDefinitionElement() {
            using var created = ExcelDocument.Create(new MemoryStream());
            CreatePivotSheet(created);
            using ExcelDocument document = SdkMarkupEdits.EditPivotAndLoad(created, "Data", pivotPart => {
                PivotFields pivotFields = Assert.IsType<PivotFields>(
                    pivotPart.PivotTableDefinition!.GetFirstChild<PivotFields>());
                for (int index = 0; index < 256; index++) {
                    pivotFields.Append(new PivotField());
                }
                pivotFields.Count = (uint)pivotFields.ChildElements.Count;
            });
            ExcelSheet sheet = document.GetSheet("Data");

            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                sheet.PlanInsertRows(
                    2,
                    options: new ExcelMutationPlanOptions {
                        MaxScannedElements = 128
                    }));

            Assert.Contains("exceeded its limit", exception.Message, StringComparison.Ordinal);
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Equal(258, SdkMarkupEdits.PivotPart(snapshot, "Data").PivotTableDefinition!
                    .GetFirstChild<PivotFields>()!.ChildElements.Count);
            }
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanCountsFormulaCellOnceAcrossReferenceAttributes() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 3).Value(0);
            ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(candidate => candidate.Reference == "C2");
            cell.CellFormula = new ExcelGridFormula("1") {
                FormulaType = ExcelFormulaKind.DataTable,
                Reference = "C2:C3",
                R1 = "A2",
                R2 = "B3"
            };

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(2);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(1, formulas.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesCrossSheetHyperlinks() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet summary = document.AddSheet("Summary");
            data.Cell(5, 1).Value("Target");
            summary.SetInternalLink(1, 1, data, "A5", display: "Target");

            ExcelRowMutationPlan plan = data.PlanInsertRows(5);

            ExcelMutationImpact hyperlinks = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "hyperlinks");
            Assert.Equal(1, hyperlinks.ItemCount);
            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "formula-references" && impact.ItemCount >= 1);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesOffice2010ValidationAndFormatting() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(2, 1).Value(1);
            var validation = new X14.DataValidation(
                new Xm.ReferenceSequence("B2:B3"));
            var formatting = new X14.ConditionalFormatting(
                new Xm.ReferenceSequence("C2:C3"));
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet =>
                worksheet.Append(
                    new ExtensionList(
                        new Extension(validation) {
                            Uri = "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}"
                        },
                        new Extension(formatting) {
                            Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}"
                        })));
            ExcelSheet sheet = document.GetSheet("Data");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(2);

            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "validation" && impact.ItemCount == 1);
            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "conditional-formatting" && impact.ItemCount == 1);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesQueryConnectionParameters() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(5, 1).Value(1);
            AttachCellBackedConnection(document, sheet, "A5");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            ExcelMutationImpact parameters = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "connection-parameters");
            Assert.Equal(1, parameters.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanPreflightsUnmirroredPendingFormulas() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            for (int column = 1; column <= 128; column++) {
                sheet.Cell(1, column).Value(column);
            }
            sheet.Cell(1, 129).Formula($"A{ExcelA1.MaxRows}");
            Assert.True(document.HasPendingDirectCellValues);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.PlanInsertRows(1));

            Assert.Contains("row limit", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.True(document.HasPendingDirectCellValues);
        }
    }
}
