using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using OfficeIMO.Word;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CompareStructureRestoresSpacingFromThePairedTableWhenCellsHaveIdenticalText() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_duplicate_table_spacing");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            CreateDocumentWithTables(source, Terms("180"), Terms("720"));
            CreateDocumentWithTables(target, Terms("180"), CreateComparisonTable(new[] { "Terms", "See contract" }));

            WordDocumentComparer.Compare(source, target, output);

            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var cells = rejected.MainDocumentPart!.Document.Body!.Elements<Table>().Select(table => table.Descendants<TableCell>().Last());
            Assert.Equal(new[] { "180", "720" }, cells.Select(cell =>
                cell.GetFirstChild<Paragraph>()!.ParagraphProperties?.SpacingBetweenLines?.After?.Value));

            static Table Terms(string spacing) {
                Table table = CreateComparisonTable(new[] { "Terms", "Initial fee" });
                TableCell details = table.Descendants<TableCell>().Last();
                details.GetFirstChild<Paragraph>()!.PrependChild(new ParagraphProperties(new SpacingBetweenLines { After = spacing }));
                details.Append(new Paragraph(new Run(new Text("Payment schedule"))), new Paragraph(new Run(new Text("Due date"))));
                return table;
            }
        }

        [Fact]
        public void CompareStructureTracksOnlyTheChangedValueOfANamedCellSetting() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_cell_setting");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            CreateDocumentWithTables(source, CreateComparisonTable(new[] { "Delivery", "Region=North" }));
            CreateDocumentWithTables(target, CreateComparisonTable(new[] { "Delivery", "Region=South" }));

            WordDocumentComparer.Compare(source, target, output);

            using var redline = WordprocessingDocument.Open(output, false);
            var cell = redline.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Last();
            Assert.Equal("Region=", cell.GetFirstChild<Paragraph>()!.GetFirstChild<Run>()?.InnerText);
            Assert.Equal("North", cell.Descendants<DeletedText>().Single().Text);
            Assert.Equal("South", cell.Descendants<InsertedRun>().Single().InnerText);
            using var accepted = WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            Assert.Equal("Region=South", accepted.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Last().InnerText);
            Assert.Equal("Region=North", rejected.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Last().InnerText);
        }

        [Fact]
        public void CompareStructureKeepsTheClosestMergedSectionWhenAnEarlierSectionIsRemoved() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_removed_merged_section");
            string source = prefix + "_source.docx", target = prefix + "_target.docx";
            Table original = CreateComparisonTable(new[] { "Inventory" }, new[] { "Stock", "Unit", "Warehouse" },
                new[] { "Budget old" }, new[] { "Travel old", "Rate old", "Total old" });
            Table edited = CreateComparisonTable(new[] { "Budget revised" }, new[] { "Travel revised", "Rate revised", "Total revised" });
            foreach (var row in original.Elements<TableRow>().Concat(edited.Elements<TableRow>())) {
                if (row.Elements<TableCell>().Skip(1).Any()) continue;
                row.GetFirstChild<TableCell>()!.PrependChild(new TableCellProperties(new GridSpan { Val = 3 }));
            }
            CreateDocumentWithTables(source, original);
            CreateDocumentWithTables(target, edited);
            WordComparisonResult result = WordDocumentComparer.Compare(source, target);
            Assert.Contains(result.Findings, f => f.Scope == WordComparisonScope.TableCell &&
                f.SourceText == "Budget old" && f.TargetText == "Budget revised");
            Assert.Contains(result.Findings, f => f.Scope == WordComparisonScope.TableCell &&
                f.SourceText == "Travel old" && f.TargetText == "Travel revised");
        }

        [Fact]
        public void CompareStructurePairsEditedRowsSharingARepeatedKey() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_repeated_row_key");
            string source = prefix + "_source.docx", target = prefix + "_target.docx";
            CreateDocumentWithTables(source, CreateComparisonTable(new[] { "K", "Alpha item" }, new[] { "K", "Beta original" }));
            CreateDocumentWithTables(target, CreateComparisonTable(new[] { "K", "Beta original edited" }, new[] { "K", "Gamma" }));

            WordComparisonResult result = WordDocumentComparer.Compare(source, target);

            Assert.Contains(result.Findings, f => f.Scope == WordComparisonScope.TableCell &&
                f.SourceText == "Beta original" && f.TargetText == "Beta original edited");
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CompareStructureRestoresParagraphsWhenACellIsCondensedAfterARowDeletion(bool withPicture) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_condensed_cell_" + withPicture);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            Table original = CreateComparisonTable(new[] { "Obsolete", "Introduction" }, new[] { "Standard commercial terms and conditions", "Initial fee" });
            TableCell details = original.Descendants<TableCell>().Last();
            details.GetFirstChild<Paragraph>()!.PrependChild(new ParagraphProperties(new SpacingBetweenLines { After = "180" }));
            details.Append(new Paragraph(new Run(new Text("Payment schedule"))), new Paragraph(new Run(new Text("Due date"))));
            CreateDocumentWithTables(source, original);
            Table replacement = CreateComparisonTable(new[] { "Standard commercial terms and conditions", "See contract" });
            Paragraph summary = replacement.Descendants<Paragraph>().Last();
            summary.PrependChild(new BookmarkStart { Name = "Terms", Id = "37" });
            summary.Append(new BookmarkEnd { Id = "37" });
            CreateDocumentWithTables(target, replacement);
            if (withPicture) {
                using var package = WordprocessingDocument.Open(target, true);
                var main = package.MainDocumentPart!;
                var image = main.AddImagePart(ImagePartType.Png);
                using var stream = File.OpenRead(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                image.FeedData(stream);
                main.Document.Body!.Descendants<TableCell>().Last().GetFirstChild<Paragraph>()!
                    .Append(new Run(CreateInlineDrawing(main.GetIdOfPart(image), 914400L, 457200L, 1U, "Terms")));
            }

            WordDocumentComparer.Compare(source, target, output);

            using var accepted = WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            var revised = accepted.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Last();
            Assert.Equal(new[] { "See contract" }, revised.Elements<Paragraph>().Select(p => p.InnerText));
            if (withPicture) Assert.NotEmpty(revised.GetFirstChild<Paragraph>()!.Descendants<DW.Inline>());
            var content = revised.Descendants().Where(e => e is BookmarkStart or Text or BookmarkEnd);
            Assert.Collection(content, e => Assert.IsType<BookmarkStart>(e),
                e => Assert.Equal("See contract", e.InnerText), e => Assert.IsType<BookmarkEnd>(e));
            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var restored = rejected.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Last();
            Assert.Equal(new[] { "Initial fee", "Payment schedule", "Due date" }, restored.Elements<Paragraph>().Select(p => p.InnerText));
            Assert.Equal("180", restored.GetFirstChild<Paragraph>()!.ParagraphProperties?.SpacingBetweenLines?.After?.Value);
        }

        [Fact]
        public void CompareStructureAlignsInsertedTablesBeforeModifiedTables() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_inserted_table_before_modified.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable terms = doc.AddTable(1, 1);
                terms.Rows[0].Cells[0].Paragraphs[0].Text("Terms");
                WordTable closing = doc.AddTable(1, 1);
                closing.Rows[0].Cells[0].Paragraphs[0].Text("Closing");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_inserted_table_before_modified.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable summary = doc.AddTable(1, 1);
                summary.Rows[0].Cells[0].Paragraphs[0].Text("Summary");
                WordTable terms = doc.AddTable(1, 1);
                terms.Rows[0].Cells[0].Paragraphs[0].Text("Terms updated");
                WordTable closing = doc.AddTable(1, 1);
                closing.Rows[0].Cells[0].Paragraphs[0].Text("Closing");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Table &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Summary");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Terms" &&
                finding.TargetText == "Terms updated");
            Assert.DoesNotContain(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Terms" &&
                finding.TargetText == "Summary");
        }

        [Fact]
        public void CompareStructureKeepsTheFirstTableAndItsLineBreakWhenALaterTableOnlySharesLetters() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_table_break");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            CreateDocumentWithTables(source, CreateComparisonTable(new[] { "Annual operating costs" }));
            Table first = CreateComparisonTable(new[] { "VAT" });
            first.Descendants<Run>().Single().Append(new Break(), new Text("UK"));
            CreateDocumentWithTables(target, first, CreateComparisonTable(new[] { "Admin" }));

            WordComparisonResult result = WordDocumentComparer.Compare(source, target, output);
            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.Table &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted && finding.TargetText == "Admin");
            using var accepted = WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            var run = accepted.MainDocumentPart!.Document.Body!.Descendants<Table>().First().Descendants<Run>().Single();
            Assert.Collection(run.ChildElements.Where(e => e is Text or Break),
                e => Assert.Equal("VAT", e.InnerText), e => Assert.IsType<Break>(e), e => Assert.Equal("UK", e.InnerText));
        }

        [Fact]
        public void CompareStructureKeepsRowsAlignedByAnUnchangedCell() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_parallel_rows");
            string source = prefix + "_source.docx", target = prefix + "_target.docx";
            CreateDocumentWithTables(source, CreateComparisonTable(
                new[] { "Retired item", "North" }, new[] { "Product B", "South" }));
            CreateDocumentWithTables(target, CreateComparisonTable(
                new[] { "Product B revised", "North" }, new[] { "Product C", "South" }));

            WordComparisonResult result = WordDocumentComparer.Compare(source, target);
            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.TableCell &&
                finding.SourceText == "Retired item" && finding.TargetText == "Product B revised");
            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.TableCell &&
                finding.SourceText == "Product B" && finding.TargetText == "Product C");
        }

        [Fact]
        public void CompareStructurePairsMergedHeadingsBeforeTheirDetailRows() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_merged_headings");
            string source = prefix + "_source.docx", target = prefix + "_target.docx";
            Table original = CreateComparisonTable(new[] { "Preface", "Notes" }, new[] { "Expenses" },
                new[] { "Travel", "Rate", "Total" }, new[] { "", "", "" });
            Table edited = CreateComparisonTable(new[] { "Budget", "Year" }, new[] { "1", "2", "3" });
            original.Elements<TableRow>().ElementAt(1).GetFirstChild<TableCell>()!.PrependChild(new TableCellProperties(new GridSpan { Val = 3 }));
            edited.Descendants<TableCell>().First().PrependChild(new TableCellProperties(new GridSpan { Val = 2 }));
            CreateDocumentWithTables(source, original);
            CreateDocumentWithTables(target, edited);

            WordComparisonResult result = WordDocumentComparer.Compare(source, target);
            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.TableCell &&
                finding.SourceText == "Expenses" && finding.TargetText == "Budget");
            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.TableCell &&
                finding.SourceText == "Travel" && finding.TargetText == "1");
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareStructureKeepsPositionWhenLaterTableTextOnlySharesIsolatedLetters(bool rows) {
            string prefix = Path.Combine(_directoryWithFiles, $"compare_table_weak_match_{rows}");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            CreateDocumentWithTables(source, CreateComparisonTable(new[] { "Annual operating costs" }));
            CreateDocumentWithTables(target, rows
                ? CreateComparisonTable(new[] { "VAT" }, new[] { "Admin" })
                : CreateComparisonTable(new[] { "VAT", "Admin" }));

            WordComparisonResult result = WordDocumentComparer.Compare(source, target, output);
            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Annual operating costs" && finding.TargetText == "VAT");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == (rows ? WordComparisonScope.TableRow : WordComparisonScope.TableCell) &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted && finding.TargetText == "Admin");

            static string[] CellText(string path) {
                using var package = WordprocessingDocument.Open(path, false);
                return package.MainDocumentPart!.Document.Body!.Descendants<TableCell>()
                    .Select(cell => cell.InnerText).Where(text => text.Length != 0).ToArray();
            }
            Assert.Equal(CellText(source), CellText(ResolveRedline(output, prefix, false)));
            Assert.Equal(CellText(target), CellText(ResolveRedline(output, prefix, true)));
        }

        [Fact]
        public void CompareStructureAlignsInsertedCellsBeforeModifiedCells() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_inserted_cell_before_modified.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(1, 2);
                SetTableTexts(table, "Owner", "Closing");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_inserted_cell_before_modified.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable table = doc.AddTable(1, 3);
                SetTableTexts(table, "Evidence", "Owner updated", "Closing");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Evidence");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Owner" &&
                finding.TargetText == "Owner updated");
        }

        [Fact]
        public void CompareStructureAlignsInsertedImagesBeforeModifiedImages() {
            string logoPath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string replacementPath = Path.Combine(_directoryWithImages, "Kulek.jpg");
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_inserted_image_before_modified.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph().AddImage(logoPath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                doc.AddParagraph().AddImage(replacementPath, OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_inserted_image_before_modified.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph().AddImage(replacementPath, OfficeIMO.OfficeLength.Pixels(120), OfficeIMO.OfficeLength.Pixels(60));
                doc.AddParagraph().AddImage(replacementPath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                doc.AddParagraph().AddImage(replacementPath, OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding inserted = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted);
            WordComparisonFinding modified = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("image[0]", inserted.Location);
            Assert.Equal("image[1]", modified.Location);
        }

        [Fact]
        public void CompareStructureDistinguishesDefaultAndFirstPageHeaders() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_default_header_variant.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.PageSetup.Header.AddParagraph("Classification: Confidential");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_first_header_variant.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.PageSetup.FirstPageHeader.AddParagraph("Classification: Confidential");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.SourceText == "Classification: Confidential");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Classification: Confidential");
        }

        [Fact]
        public void CompareStructurePreservesMovedFootnoteReferenceMarkers() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_moved_footnote_marker.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Policy").AddFootNote("Policy note");
                doc.AddParagraph("Policy");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_moved_footnote_marker.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Policy");
                doc.AddParagraph("Policy").AddFootNote("Policy note");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                ((finding.SourceText?.Contains("[FootnoteReference:", System.StringComparison.Ordinal) ?? false) ||
                 (finding.TargetText?.Contains("[FootnoteReference:", System.StringComparison.Ordinal) ?? false)));
        }

        [Fact]
        public void CompareStructureTraversesTablesAndImagesInsideNotes() {
            string logoPath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string replacementPath = Path.Combine(_directoryWithImages, "Kulek.jpg");
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_note_tables_images.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Footnote anchor").AddFootNote("Footnote body");
                doc.AddParagraph("Endnote anchor").AddEndNote("Endnote body");
                doc.Save();
            }

            AppendTableAndImageToFirstFootnote(sourcePath, "Footnote table pending", logoPath);
            AppendTableAndImageToFirstEndnote(sourcePath, "Endnote table pending", logoPath);

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_note_tables_images.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Footnote anchor").AddFootNote("Footnote body");
                doc.AddParagraph("Endnote anchor").AddEndNote("Endnote body");
                doc.Save();
            }

            AppendTableAndImageToFirstFootnote(targetPath, "Footnote table approved", replacementPath);
            AppendTableAndImageToFirstEndnote(targetPath, "Endnote table approved", replacementPath);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Footnote table pending" &&
                finding.TargetText == "Footnote table approved");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Endnote table pending" &&
                finding.TargetText == "Endnote table approved");
            Assert.True(result.Findings.Count(finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Modified) >= 2);
        }

        [Fact]
        public void CompareStructureKeysNoteTableSnapshotsByStableNoteIds() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_note_table_stable_id.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Stable footnote anchor").AddFootNote("Stable footnote body");
                doc.Save();
            }

            SetReferencedFootnoteIds(sourcePath, 10);
            AppendTableToFootnote(sourcePath, 10, "Stable footnote table");

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_note_table_stable_id.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Inserted footnote anchor").AddFootNote("Inserted footnote body");
                doc.AddParagraph("Stable footnote anchor").AddFootNote("Stable footnote body");
                doc.Save();
            }

            SetReferencedFootnoteIds(targetPath, 9, 10);
            AppendTableToFootnote(targetPath, 10, "Stable footnote table");

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.DoesNotContain(result.Findings, finding =>
                finding.Scope is WordComparisonScope.Table or WordComparisonScope.TableCell);
        }

        [Fact]
        public void CompareStructureSplitsChangedParagraphMovedAcrossParts() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_changed_body_to_header.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Status: Pending");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_changed_body_to_header.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.PageSetup.Header.AddParagraph("Status: Approved");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.SourceText == "Status: Pending");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Status: Approved");
            Assert.DoesNotContain(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Status: Pending" &&
                finding.TargetText == "Status: Approved");
        }

        [Fact]
        public void CompareStructureIgnoresPictureLocalDrawingIds() {
            string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_picture_local_ids.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_picture_local_ids.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                doc.Save();
            }

            MutatePictureLocalDrawingIds(targetPath, 4242U, "Different local picture id");

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.DoesNotContain(result.Findings, finding => finding.Scope == WordComparisonScope.Image);
        }

        [Fact]
        public void CompareStructureAlignsMultipleInsertedParagraphsBeforeModifiedParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_multiple_inserted_paragraphs_before_modified.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Status: Pending");
                doc.AddParagraph("Closing");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_multiple_inserted_paragraphs_before_modified.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Evidence row one");
                doc.AddParagraph("Evidence row two");
                doc.AddParagraph("Status: Approved");
                doc.AddParagraph("Closing");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Evidence row one");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Evidence row two");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Status: Pending" &&
                finding.TargetText == "Status: Approved");
            Assert.DoesNotContain(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Status: Pending" &&
                finding.TargetText == "Evidence row one");
        }

        [Fact]
        public void CompareStructureAlignsModifiedParagraphInMiddleOfLargeInsertionRange() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_large_inserted_paragraph_range.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Status: Pending");
                doc.AddParagraph("Closing");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_large_inserted_paragraph_range.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                for (int index = 0; index < 300; index++) {
                    doc.AddParagraph("Evidence before " + index);
                }

                doc.AddParagraph("Status: Approved");
                for (int index = 0; index < 300; index++) {
                    doc.AddParagraph("Evidence after " + index);
                }

                doc.AddParagraph("Closing");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Equal(600, result.Findings.Count(finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText?.StartsWith("Evidence ", StringComparison.Ordinal) == true));
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Status: Pending" &&
                finding.TargetText == "Status: Approved");
            Assert.DoesNotContain(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Status: Pending" &&
                finding.TargetText?.StartsWith("Evidence ", StringComparison.Ordinal) == true);
        }

        [Fact]
        public void CompareStructureRetainsModifiedParagraphWithStrongInternalMatch() {
            string sharedMiddle = string.Concat(Enumerable.Repeat("shared middle content ", 12));
            string sourceText = "A source start " + sharedMiddle + " source end";
            string targetText = "B target start " + sharedMiddle + " target end";
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_internal_alignment.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph(sourceText);
                doc.AddParagraph("Closing");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_internal_alignment.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                for (int index = 0; index < 260; index++) {
                    doc.AddParagraph("A inserted candidate " + index);
                }

                doc.AddParagraph(targetText);
                doc.AddParagraph("Closing");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == sourceText &&
                finding.TargetText == targetText);
            Assert.DoesNotContain(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == sourceText &&
                finding.TargetText?.StartsWith("A inserted candidate ", StringComparison.Ordinal) == true);
        }

        [Fact]
        public void CompareStructureRetainsModifiedParagraphWithShiftedInternalMatch() {
            string sharedMiddle = string.Concat(Enumerable.Range(0, 512).Select(index => index % 2 == 0 ? 'x' : 'y'));
            string sourceText = "A" + sharedMiddle + "ZXCVBNMASD";
            string targetText = "B12345" + sharedMiddle + "QWERT";
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_shifted_internal_alignment.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph(sourceText);
                doc.AddParagraph("Closing");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_shifted_internal_alignment.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                for (int index = 0; index < 260; index++) {
                    doc.AddParagraph("A inserted candidate " + index);
                }

                doc.AddParagraph(targetText);
                doc.AddParagraph("Closing");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == sourceText &&
                finding.TargetText == targetText);
            Assert.DoesNotContain(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == sourceText &&
                finding.TargetText?.StartsWith("A inserted candidate ", StringComparison.Ordinal) == true);
        }

        [Fact]
        public void CompareStructureReadsExplicitNormalFootnotes() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_explicit_normal_footnote.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Policy").AddFootNote("Legal note pending");
                doc.Save();
            }

            MarkFirstFootnoteAsExplicitNormal(sourcePath);

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_explicit_normal_footnote.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Policy").AddFootNote("Legal note approved");
                doc.Save();
            }

            MarkFirstFootnoteAsExplicitNormal(targetPath);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Legal note pending" &&
                finding.TargetText == "Legal note approved");
        }

        [Fact]
        public void CompareStructureSkipsUnreferencedHeaderParts() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_unref_header.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Body");
                doc.Save();
            }

            AddUnreferencedHeaderParagraph(sourcePath, "Dormant header");

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_unref_header.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Body");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.DoesNotContain(result.Findings, finding =>
                (finding.SourceText?.Contains("Dormant header", System.StringComparison.Ordinal) ?? false) ||
                (finding.TargetText?.Contains("Dormant header", System.StringComparison.Ordinal) ?? false));
        }

        [Fact]
        public void CompareStructurePreservesSymbolRuns() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_symbol_run.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("placeholder");
                doc.Save();
            }

            ReplaceBodyParagraph(sourcePath, CreateSymbolParagraph("Choice ", "Wingdings", "F0FC"));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_symbol_run.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("placeholder");
                doc.Save();
            }

            ReplaceBodyParagraph(targetPath, CreateSymbolParagraph("Choice ", "Wingdings", "F0A3"));

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                (finding.SourceText?.Contains("[Symbol:Wingdings:F0FC]", System.StringComparison.Ordinal) ?? false) &&
                (finding.TargetText?.Contains("[Symbol:Wingdings:F0A3]", System.StringComparison.Ordinal) ?? false));
        }

        [Fact]
        public void CompareStructureDistinguishesLiteralBreakMarkerTextFromRealBreaks() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_literal_page_break_marker.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Before[PageBreak]After");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_real_page_break_marker.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("placeholder");
                doc.Save();
            }

            ReplaceBodyParagraph(targetPath, new Paragraph(
                new Run(new Text("Before")),
                new Run(new Break { Type = BreakValues.Page }),
                new Run(new Text("After"))));

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Before[PageBreak]After" &&
                finding.TargetText == "Before[PageBreak]After");
        }

        private static void AppendTableAndImageToFirstFootnote(string path, string tableText, string imagePath) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            Footnote footnote = document.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>().First(item => item.Type == null);
            footnote.Append(CreateOneCellTable(tableText));
            AppendNoteImage(document.MainDocumentPart.FootnotesPart, footnote, imagePath);
            document.MainDocumentPart.FootnotesPart.Footnotes.Save();
        }

        private static void AppendTableToFootnote(string path, long footnoteId, string tableText) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            Footnote footnote = document.MainDocumentPart!.FootnotesPart!.Footnotes!
                .Elements<Footnote>()
                .First(item => item.Id?.Value == footnoteId);
            footnote.Append(CreateOneCellTable(tableText));
            document.MainDocumentPart.FootnotesPart.Footnotes.Save();
        }

        private static void AppendParagraphToFootnote(string path, long footnoteId, string text) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            Footnote footnote = document.MainDocumentPart!.FootnotesPart!.Footnotes!
                .Elements<Footnote>()
                .First(item => item.Id?.Value == footnoteId);
            footnote.Append(new Paragraph(new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve })));
            document.MainDocumentPart.FootnotesPart.Footnotes.Save();
        }

        private static void SetReferencedFootnoteIds(string path, params long[] ids) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            FootnoteReference[] references = document.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>().ToArray();
            Footnote[] footnotes = document.MainDocumentPart.FootnotesPart!.Footnotes!
                .Elements<Footnote>()
                .Where(item => item.Type == null || item.Type.Value == FootnoteEndnoteValues.Normal)
                .ToArray();

            Assert.True(ids.Length <= references.Length, "Not enough footnote references to assign stable ids.");
            Assert.True(ids.Length <= footnotes.Length, "Not enough footnotes to assign stable ids.");
            for (int index = 0; index < ids.Length; index++) {
                references[index].Id = ids[index];
                footnotes[index].Id = ids[index];
            }

            document.MainDocumentPart.Document.Save();
            document.MainDocumentPart.FootnotesPart.Footnotes.Save();
        }

        private static void AppendTableAndImageToFirstEndnote(string path, string tableText, string imagePath) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            Endnote endnote = document.MainDocumentPart!.EndnotesPart!.Endnotes!.Elements<Endnote>().First(item => item.Type == null);
            endnote.Append(CreateOneCellTable(tableText));
            AppendNoteImage(document.MainDocumentPart.EndnotesPart, endnote, imagePath);
            document.MainDocumentPart.EndnotesPart.Endnotes.Save();
        }

        private static Table CreateOneCellTable(string text) {
            return new Table(
                new TableRow(
                    new TableCell(
                        new Paragraph(
                            new Run(
                                new Text(text))))));
        }

        private static void AppendNoteImage(FootnotesPart part, OpenXmlElement container, string imagePath) {
            ImagePart imagePart = Path.GetExtension(imagePath).Equals(".jpg", System.StringComparison.OrdinalIgnoreCase) ||
                                  Path.GetExtension(imagePath).Equals(".jpeg", System.StringComparison.OrdinalIgnoreCase)
                ? part.AddImagePart(ImagePartType.Jpeg)
                : part.AddImagePart(ImagePartType.Png);
            FeedNoteImage(part, imagePart, container, imagePath);
        }

        private static void AppendNoteImage(EndnotesPart part, OpenXmlElement container, string imagePath) {
            ImagePart imagePart = Path.GetExtension(imagePath).Equals(".jpg", System.StringComparison.OrdinalIgnoreCase) ||
                                  Path.GetExtension(imagePath).Equals(".jpeg", System.StringComparison.OrdinalIgnoreCase)
                ? part.AddImagePart(ImagePartType.Jpeg)
                : part.AddImagePart(ImagePartType.Png);
            FeedNoteImage(part, imagePart, container, imagePath);
        }

        private static void FeedNoteImage(OpenXmlPartContainer part, ImagePart imagePart, OpenXmlElement container, string imagePath) {
            using (FileStream stream = File.OpenRead(imagePath)) {
                imagePart.FeedData(stream);
            }

            string relationshipId = part.GetIdOfPart(imagePart);
            container.Append(new Paragraph(new Run(CreateInlineDrawing(relationshipId, 914400L, 457200L, 1U, "Note image"))));
        }

        private static DocumentFormat.OpenXml.Wordprocessing.Drawing CreateInlineDrawing(string relationshipId, long widthEmu, long heightEmu, uint id, string name) {
            return new DocumentFormat.OpenXml.Wordprocessing.Drawing(
                new DW.Inline(
                    new DW.Extent { Cx = widthEmu, Cy = heightEmu },
                    new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                    new DW.DocProperties { Id = id, Name = name },
                    new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                    new A.Graphic(
                        new A.GraphicData(
                            new PIC.Picture(
                                new PIC.NonVisualPictureProperties(
                                    new PIC.NonVisualDrawingProperties { Id = id, Name = name },
                                    new PIC.NonVisualPictureDrawingProperties()),
                                new PIC.BlipFill(
                                    new A.Blip { Embed = relationshipId },
                                    new A.Stretch(new A.FillRectangle())),
                                new PIC.ShapeProperties(
                                    new A.Transform2D(
                                        new A.Offset { X = 0L, Y = 0L },
                                        new A.Extents { Cx = widthEmu, Cy = heightEmu }),
                                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                        { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
                { DistanceFromTop = 0U, DistanceFromBottom = 0U, DistanceFromLeft = 0U, DistanceFromRight = 0U });
        }

        private static void MutatePictureLocalDrawingIds(string path, uint id, string name) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            foreach (PIC.NonVisualDrawingProperties properties in document.MainDocumentPart!.Document.Descendants<PIC.NonVisualDrawingProperties>()) {
                properties.Id = id;
                properties.Name = name;
            }

            document.MainDocumentPart.Document.Save();
        }

        private static void MarkFirstFootnoteAsExplicitNormal(string path) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            Footnote footnote = document.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>().First(item => item.Type == null);
            footnote.Type = FootnoteEndnoteValues.Normal;
            document.MainDocumentPart.FootnotesPart.Footnotes.Save();
        }

        private static void AddUnreferencedHeaderParagraph(string path, string text) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            HeaderPart headerPart = document.MainDocumentPart!.AddNewPart<HeaderPart>();
            headerPart.Header = new Header(new Paragraph(new Run(new Text(text))));
            headerPart.Header.Save();
        }

        private static Paragraph CreateSymbolParagraph(string prefix, string font, string symbolChar) {
            return new Paragraph(
                new Run(new Text(prefix)),
                new Run(new SymbolChar { Font = font, Char = symbolChar }));
        }

        private static void ReplaceBodyParagraph(string path, Paragraph paragraph) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            Body body = document.MainDocumentPart!.Document.Body!;
            body.RemoveAllChildren();
            body.Append(paragraph);
            document.MainDocumentPart.Document.Save();
        }
    }
}
