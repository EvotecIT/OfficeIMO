using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CompareDetectsInsertedText() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_insert.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Hello");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_insert.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Hello World");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            AssertTrackedChangesRoundTrip(outputPath, "Hello", "Hello World");
        }

        [Fact]
        public void CompareDetectsDeletedText() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_delete.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Hello World");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_delete.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Hello");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            AssertTrackedChangesRoundTrip(outputPath, "Hello World", "Hello");
        }

        [Fact]
        public void CompareDetectsFormattingChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_format.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Hello");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_format.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                var p = doc.AddParagraph("Hello");
                p.Bold = true;
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            using WordDocument result = WordDocument.Load(outputPath);
            Body body = WordPartXml.Body(result);
            Run run = body.Descendants<Run>().First();
            Assert.NotNull(run.RunProperties);
            Assert.NotNull(run.RunProperties!.RunPropertiesChange);
        }

        [Fact]
        public void CompareDetectsInsertedTableRow() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_row_insert.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Row1");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_row_insert.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable table = doc.AddTable(2, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Row1");
                table.Rows[1].Cells[0].Paragraphs[0].Text("Row2");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            using WordDocument result = WordDocument.Load(outputPath);
            Body body = WordPartXml.Body(result);
            InsertedRun? ins = body.Descendants<InsertedRun>().FirstOrDefault(r => r.InnerText == "Row2");
            Assert.NotNull(ins);
        }

        [Fact]
        public void CompareMarksATableOnlyTheTargetHasAsInsertedBeforeTheFinalSection() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_table_insert.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Intro");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_table_insert.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Intro");
                doc.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("Added cell");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            using WordDocument result = WordDocument.Load(outputPath);
            Body body = WordPartXml.Body(result);
            Table table = Assert.Single(body.Elements<Table>());
            Assert.Contains(table.Descendants<InsertedRun>(), run => run.InnerText == "Added cell");
            Assert.IsType<SectionProperties>(body.LastChild);
        }

        [Fact]
        public void CompareDetectsDeletedTableRow() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_row_delete.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(2, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Row1");
                table.Rows[1].Cells[0].Paragraphs[0].Text("Row2");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_row_delete.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable table = doc.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Row1");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            using WordDocument result = WordDocument.Load(outputPath);
            Body body = WordPartXml.Body(result);
            DeletedRun? del = body.Descendants<DeletedRun>().FirstOrDefault(r => r.InnerText == "Row2");
            Assert.NotNull(del);
        }

        [Fact]
        public void CompareDetectsImageReplacement() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_image.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_image.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "snail.bmp"));
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            using WordDocument result = WordDocument.Load(outputPath);
            Body body = WordPartXml.Body(result);
            Assert.Contains(body.Descendants<InsertedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            Assert.Contains(body.Descendants<DeletedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
        }

        [Fact]
        public void AcceptingADeletedParagraphRemovesTheWholeParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_paragraph_delete.docx");
            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_paragraph_delete.docx");
            foreach ((string path, string[] paragraphs) in new[] {
                (sourcePath, new[] { "Opening", "Removed middle", "Closing" }), (targetPath, new[] { "Opening", "Closing" }) }) {
                using WordDocument doc = WordDocument.Create(path);
                foreach (string text in paragraphs) doc.AddParagraph(text);
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            using WordDocument result = WordDocument.Load(outputPath);
            result.AcceptRevisions();

            Assert.Equal(new[] { "Opening", "Closing" }, result.Paragraphs.Select(paragraph => paragraph.Text).ToArray());
        }

        [Fact]
        public void CompareKeepsAnUnchangedPictureInACellWhoseTextChanged() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_cell_picture.docx");
            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_cell_picture.docx");
            foreach ((string path, string text) in new[] { (sourcePath, "Draft"), (targetPath, "Final") }) {
                using WordDocument doc = WordDocument.Create(path);
                WordParagraph paragraph = doc.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
                paragraph.Text(text);
                paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            using WordDocument result = WordDocument.Load(outputPath);
            TableCell cell = Assert.Single(WordPartXml.Body(result).Descendants<TableCell>());
            Assert.Contains(cell.Descendants<InsertedRun>(), run => run.InnerText == "Final");
            Assert.Single(cell.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());

            // The text sharing the picture's run is tracked once, so accepting or rejecting leaves one version of it.
            foreach ((bool accept, string expected) in new[] { (true, "Final"), (false, "Draft") }) {
                using WordDocument reviewed = WordDocument.Load(outputPath);
                if (accept) reviewed.AcceptRevisions(); else reviewed.RejectRevisions();
                Assert.Equal(expected, string.Concat(reviewed.Tables[0].Rows[0].Cells[0].Paragraphs.Select(paragraph => paragraph.Text)));
            }
        }

        [Fact]
        public void CompareDetectsInsertedTableCellInExistingRow() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_cell_insert.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Left");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_cell_insert.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable table = doc.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Left");
                table.Rows[0].Cells[1].Paragraphs[0].Text("Right");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            using WordDocument result = WordDocument.Load(outputPath);
            Assert.Equal(2, result.Tables[0].Rows[0].CellCount);

            Body body = WordPartXml.Body(result);
            InsertedRun? ins = body.Descendants<InsertedRun>().FirstOrDefault(r => r.InnerText == "Right");
            Assert.NotNull(ins);
        }

        [Fact]
        public void ComparePreservesListFormattingOnChangedParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_list_format.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                var list = doc.AddList(WordListStyle.Numbered);
                list.AddItem("Item 1");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_list_format.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                var list = doc.AddList(WordListStyle.Numbered);
                list.AddItem("Item 1 updated");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            using WordDocument result = WordDocument.Load(outputPath);
            WordParagraph? listParagraph = result.Paragraphs.FirstOrDefault(p => p.Text.Contains("Item 1"));

            Assert.NotNull(listParagraph);
            Assert.True(listParagraph!.IsListItem);
        }

        [Fact]
        public void CompareStructureReportsParagraphChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_paragraph.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Status: Draft");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_paragraph.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Status: Approved");
                doc.AddParagraph("Scope: Added");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.True(result.HasChanges);
            WordComparisonFinding modified = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("paragraph[0]", modified.Location);
            Assert.Equal("Status: Draft", modified.SourceText);
            Assert.Equal("Status: Approved", modified.TargetText);

            WordComparisonFinding inserted = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted);
            Assert.Equal("paragraph[1]", inserted.Location);
            Assert.Equal("Scope: Added", inserted.TargetText);
        }

        [Fact]
        public void CompareStructureReportsTableCellAndRowChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_table.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Control");
                table.Rows[0].Cells[1].Paragraphs[0].Text("Open");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_table.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable table = doc.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Control");
                table.Rows[0].Cells[1].Paragraphs[0].Text("Closed");
                table.Rows[1].Cells[0].Paragraphs[0].Text("Evidence");
                table.Rows[1].Cells[1].Paragraphs[0].Text("Added");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding cell = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("table[0]/row[0]/cell[1]", cell.Location);
            Assert.Equal("Open", cell.SourceText);
            Assert.Equal("Closed", cell.TargetText);

            WordComparisonFinding row = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableRow &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted);
            Assert.Equal("table[0]/row[1]", row.Location);
            Assert.Equal("Evidence | Added", row.TargetText);
        }

        [Fact]
        public void CompareStructureReportsImageReplacement() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_image.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_image.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "snail.bmp"));
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding image = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("image[0]", image.Location);
            Assert.Equal("Image payload changed.", image.Message);
        }

        [Fact]
        public void CompareStructureAlignsParagraphInsertionsWithoutFalseShiftChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_paragraph_alignment.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Service Agreement").Style = WordParagraphStyle.Heading1;
                doc.AddParagraph("Payment is due within 30 days.");
                doc.AddParagraph("Audit logs must be retained for 90 days.");
                doc.AddParagraph("Both parties accept the terms.");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_paragraph_alignment.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Service Agreement").Style = WordParagraphStyle.Heading1;
                doc.AddParagraph("Payment is due within 14 days.");
                doc.AddParagraph("Late payment requires written escalation.");
                doc.AddParagraph("Audit logs must be retained for 90 days.");
                doc.AddParagraph("Both parties accept the terms.");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Equal(2, result.Findings.Count);
            WordComparisonFinding modified = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("paragraph[1]", modified.Location);
            Assert.Equal("Payment is due within 30 days.", modified.SourceText);
            Assert.Equal("Payment is due within 14 days.", modified.TargetText);

            WordComparisonFinding inserted = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted);
            Assert.Equal("paragraph[2]", inserted.Location);
            Assert.Equal("Late payment requires written escalation.", inserted.TargetText);
            Assert.DoesNotContain(result.Findings, finding => finding.TargetText == "Audit logs must be retained for 90 days.");
        }

        [Fact]
        public void CompareStructureAlignsTableRowsAroundInsertedEvidenceRows() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_table_alignment.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(3, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Control");
                table.Rows[0].Cells[1].Paragraphs[0].Text("Owner");
                table.Rows[1].Cells[0].Paragraphs[0].Text("MFA");
                table.Rows[1].Cells[1].Paragraphs[0].Text("Security");
                table.Rows[2].Cells[0].Paragraphs[0].Text("Logging");
                table.Rows[2].Cells[1].Paragraphs[0].Text("Platform");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_table_alignment.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable table = doc.AddTable(4, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Control");
                table.Rows[0].Cells[1].Paragraphs[0].Text("Owner");
                table.Rows[1].Cells[0].Paragraphs[0].Text("MFA");
                table.Rows[1].Cells[1].Paragraphs[0].Text("Identity");
                table.Rows[2].Cells[0].Paragraphs[0].Text("Review");
                table.Rows[2].Cells[1].Paragraphs[0].Text("Compliance");
                table.Rows[3].Cells[0].Paragraphs[0].Text("Logging");
                table.Rows[3].Cells[1].Paragraphs[0].Text("Platform");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Equal(2, result.Findings.Count);
            WordComparisonFinding cell = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("table[0]/row[1]/cell[1]", cell.Location);
            Assert.Equal("Security", cell.SourceText);
            Assert.Equal("Identity", cell.TargetText);

            WordComparisonFinding row = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableRow &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted);
            Assert.Equal("table[0]/row[2]", row.Location);
            Assert.Equal("Review | Compliance", row.TargetText);
            Assert.DoesNotContain(result.Findings, finding => finding.TargetText == "Logging | Platform");
        }

        [Fact]
        public void CompareStructureAlignsImagesAroundInsertedImages() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_image_alignment.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                doc.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "snail.bmp"));
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_image_alignment.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                doc.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"));
                doc.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "snail.bmp"));
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding image = Assert.Single(result.Findings);
            Assert.Equal(WordComparisonScope.Image, image.Scope);
            Assert.Equal(WordComparisonChangeKind.Inserted, image.ChangeKind);
            Assert.Equal("image[1]", image.Location);
            Assert.Equal(1, image.TargetIndex);
        }

        [Fact]
        public void CompareStructureTreatsFormattedRunsAsOneLogicalParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_formatted_runs.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Project Alpha approved.");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_formatted_runs.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordParagraph paragraph = doc.AddParagraph("Project ");
                paragraph.AddText("Alpha").Bold = true;
                paragraph.AddText(" approved.");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                    CompareRunFormatting = false
                });

            Assert.Empty(result.Findings);
        }

        [Fact]
        public void CompareStructureAlignsTableCellsAroundInsertedCells() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_cell_alignment.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(1, 3);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Control");
                table.Rows[0].Cells[1].Paragraphs[0].Text("Owner");
                table.Rows[0].Cells[2].Paragraphs[0].Text("Status");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_cell_alignment.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable table = doc.AddTable(1, 4);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Control");
                table.Rows[0].Cells[1].Paragraphs[0].Text("Evidence");
                table.Rows[0].Cells[2].Paragraphs[0].Text("Owner");
                table.Rows[0].Cells[3].Paragraphs[0].Text("Status");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding cell = Assert.Single(result.Findings);
            Assert.Equal(WordComparisonScope.TableCell, cell.Scope);
            Assert.Equal(WordComparisonChangeKind.Inserted, cell.ChangeKind);
            Assert.Equal("table[0]/row[0]/cell[1]", cell.Location);
            Assert.Equal("Evidence", cell.TargetText);
        }

        [Fact]
        public void CompareStructureFindsNestedTableCellChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_nested_table.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(1, 1);
                WordTable nested = table.Rows[0].Cells[0].AddTable(1, 1);
                nested.Rows[0].Cells[0].Paragraphs[0].Text("Evidence pending");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_nested_table.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable table = doc.AddTable(1, 1);
                WordTable nested = table.Rows[0].Cells[0].AddTable(1, 1);
                nested.Rows[0].Cells[0].Paragraphs[0].Text("Evidence approved");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding cell = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.SourceText == "Evidence pending" &&
                finding.TargetText == "Evidence approved");
            Assert.Equal("table[1]/row[0]/cell[0]", cell.Location);
        }

        [Fact]
        public void CompareStructureAlignsTablesAroundInsertedTables() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_table_insert_alignment.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Existing terms");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_table_insert_alignment.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable inserted = doc.AddTable(1, 1);
                inserted.Rows[0].Cells[0].Paragraphs[0].Text("New summary");
                WordTable table = doc.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Existing terms");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding tableFinding = Assert.Single(result.Findings);
            Assert.Equal(WordComparisonScope.Table, tableFinding.Scope);
            Assert.Equal(WordComparisonChangeKind.Inserted, tableFinding.ChangeKind);
            Assert.Equal("table[0]", tableFinding.Location);
            Assert.Equal("New summary", tableFinding.TargetText);
        }

        [Fact]
        public void CompareStructurePreservesVisibleParagraphWhitespaceAndBlankParagraphs() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_visible_whitespace.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = doc.AddParagraph("Column A");
                paragraph.AddTab();
                paragraph.AddText("Column B");
                doc.AddParagraph("Closing");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_visible_whitespace.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordParagraph paragraph = doc.AddParagraph("Column A");
                paragraph.AddBreak();
                paragraph.AddText("Column B");
                doc.AddParagraph();
                doc.AddParagraph("Closing");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding modified = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("Column A\tColumn B", modified.SourceText);
            Assert.Equal("Column A\nColumn B", modified.TargetText);

            WordComparisonFinding inserted = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted);
            Assert.Equal("paragraph[1]", inserted.Location);
            Assert.Equal(string.Empty, inserted.TargetText);
        }

        [Fact]
        public void CompareStructureTreatsFormattedTableCellRunsAsOneLogicalParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_cell_formatted_runs.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordTable table = doc.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text("Project Alpha approved");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_cell_formatted_runs.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordTable table = doc.AddTable(1, 1);
                WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
                paragraph.Text("Project ");
                paragraph.AddText("Alpha").Bold = true;
                paragraph.AddText(" approved");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding finding = Assert.Single(result.Findings);
            Assert.Equal("Table cell formatting changed.", finding.Message);
            Assert.Equal("Project Alpha approved", finding.TargetText);

            WordComparisonResult textOnly = WordDocumentComparer.Compare(sourcePath, targetPath, options:
                new WordComparisonOptions { CompareRunFormatting = false, CompareEffectiveFormatting = false });
            Assert.Empty(textOnly.Findings);
        }

        [Fact]
        public void CompareStructureIncludesHeaderFooterParagraphsAndTables() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_header_footer.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.PageSetup.Header.AddParagraph("Classification: Internal");
                WordTable footerTable = doc.PageSetup.Footer.AddTable(1, 2);
                footerTable.Rows[0].Cells[0].Paragraphs[0].Text("Owner");
                footerTable.Rows[0].Cells[1].Paragraphs[0].Text("Platform");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_header_footer.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.PageSetup.Header.AddParagraph("Classification: Confidential");
                WordTable footerTable = doc.PageSetup.Footer.AddTable(1, 2);
                footerTable.Rows[0].Cells[0].Paragraphs[0].Text("Owner");
                footerTable.Rows[0].Cells[1].Paragraphs[0].Text("Security");
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding paragraph = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("Classification: Internal", paragraph.SourceText);
            Assert.Equal("Classification: Confidential", paragraph.TargetText);

            WordComparisonFinding cell = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("Platform", cell.SourceText);
            Assert.Equal("Security", cell.TargetText);
        }

        [Fact]
        public void CompareStructureReportsExternalLinkedImageChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_external_image.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph().AddLinkedImage(new Uri("https://example.com/logo-a.png"), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_external_image.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph().AddLinkedImage(new Uri("https://example.com/logo-b.png"), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding image = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("[Image: https://example.com/logo-a.png]", image.SourceText);
            Assert.Equal("[Image: https://example.com/logo-b.png]", image.TargetText);
        }

        [Fact]
        public void CompareStructureIncludesHeaderImages() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_source_header_image.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.PageSetup.Header.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_target_header_image.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.PageSetup.Header.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"));
                doc.Save();
            }

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            WordComparisonFinding image = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("image[0]", image.Location);
        }

        // Accepting every tracked change must give the target text and rejecting them the source text, as in Word.
        [Fact]
        public void CompareMarksOnlyChangedWordsAndKeepsRunFormatting() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_words.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = doc.AddParagraph("The quick ");
                paragraph.AddText("brown").Bold = true;
                paragraph.AddText(" fox jumps.");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_words.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordParagraph paragraph = doc.AddParagraph("The slow ");
                paragraph.AddText("brown").Italic = true;
                paragraph.AddText(" fox jumps high.");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using (WordDocument result = WordDocument.Load(outputPath)) {
                Body body = WordPartXml.Body(result);
                Assert.Equal(new[] { "quick" }, body.Descendants<DeletedRun>().Select(deleted => deleted.InnerText).ToArray());
                Assert.Equal(new[] { "slow", " high" }, body.Descendants<InsertedRun>().Select(inserted => inserted.InnerText).ToArray());
                Run brown = body.Descendants<Run>().Single(run => run.InnerText == "brown");
                Assert.NotNull(brown.RunProperties!.Italic);
                Assert.NotNull(brown.RunProperties.RunPropertiesChange!.Descendants<Bold>().SingleOrDefault());
            }

            AssertTrackedChangesRoundTrip(outputPath, "The quick brown fox jumps.", "The slow brown fox jumps high.");

            // With formatting findings kept report-only, the text changes carry no formatting revisions.
            string textOnlyPath = Path.ChangeExtension(targetPath, ".text-only.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, textOnlyPath, new WordComparisonOptions { TrackFormattingFindings = false });
            using (WordDocument textOnly = WordDocument.Load(textOnlyPath)) {
                Assert.Empty(WordPartXml.Body(textOnly).Descendants<RunPropertiesChange>());
            }
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                WordParagraph brown = rejected.Paragraphs.Single(paragraph => paragraph.Text == "brown");
                Assert.True(brown.Bold);
                Assert.False(brown.Italic);
            }
        }

        [Fact]
        public void CompareTracksWholeParagraphsAndRewordedParagraphsLikeWord() {
            string[] source = { "Intro", "The committee approved the annual budget for the next fiscal year.", "This clause is removed.", "End" };
            string[] target = { "Intro", "The board approved the revised budget for the next fiscal year.", "End", "A closing paragraph is added." };
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_paragraphs.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                foreach (string text in source) doc.AddParagraph(text);
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_paragraphs.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                foreach (string text in target) doc.AddParagraph(text);
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using (WordDocument result = WordDocument.Load(outputPath)) {
                Body body = WordPartXml.Body(result);
                string[] deleted = body.Descendants<DeletedRun>().Select(run => run.InnerText).ToArray();
                Assert.Contains("committee", deleted);
                Assert.Contains("annual", deleted);
                Assert.DoesNotContain(deleted, text => text.Contains("approved", StringComparison.Ordinal));
            }

            // Whole inserted and deleted paragraphs carry their paragraph marks, so neither side keeps an empty paragraph.
            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(target, WordPartXml.Body(accepted).Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
            }

            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(source, WordPartXml.Body(rejected).Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
            }
        }

        [Fact]
        public void CompareKeepsHyperlinksAndRunFormattingInChangedParagraphs() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_structure.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = doc.AddParagraph("See ");
                paragraph.AddHyperlink("the portal", new Uri("https://example.com/portal"));
                paragraph.AddText(" today").Bold = true;
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_structure.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordParagraph paragraph = doc.AddParagraph("Visit ");
                paragraph.AddHyperlink("the portal", new Uri("https://example.com/portal"));
                paragraph.AddText(" now").Italic = true;
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using (WordDocument compared = WordDocument.Load(outputPath)) {
                // Deleted runs hold deleted text, as Word writes them.
                Body body = WordPartXml.Body(compared);
                Assert.All(body.Descendants<DeletedRun>(), deleted => Assert.Empty(deleted.Descendants<Text>()));
                // The words around the link changed, not the link.
                Assert.Equal("the portal", Assert.Single(body.Descendants<Hyperlink>()).InnerText);
                Assert.DoesNotContain(body.Descendants<DeletedText>(), text => text.Text == "the portal");
            }

            // Both sides keep their hyperlink and the formatting of each run.
            AssertResolvedParagraph(outputPath, accept: true, "Visit the portal now", "https://example.com/portal", run => run.InnerText == "now" && run.RunProperties?.Italic != null);
            AssertResolvedParagraph(outputPath, accept: false, "See the portal today", "https://example.com/portal", run => run.InnerText == "today" && run.RunProperties?.Bold != null);
        }

        [Fact]
        public void CompareTracksChangedHyperlinkTargetsInPlace() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_link_target.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Portal: ").AddHyperlink("Open portal", new Uri("https://example.com/source"));
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_link_target.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Portal: ").AddHyperlink("Open portal", new Uri("https://example.com/target"));
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);
            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.Hyperlink);

            using (WordDocument compared = WordDocument.Load(outputPath)) {
                Body body = WordPartXml.Body(compared);
                Assert.Equal("Open portal", string.Concat(body.Descendants<DeletedText>().Select(text => text.Text)));
                Assert.Equal("Portal: Open portal", string.Concat(body.Descendants<Text>().Select(text => text.Text)));
                Assert.Single(body.Elements<Paragraph>());
            }

            AssertResolvedParagraph(outputPath, accept: true, "Portal: Open portal", "https://example.com/target", _ => true);
            AssertResolvedParagraph(outputPath, accept: false, "Portal: Open portal", "https://example.com/source", _ => true);
        }

        [Fact]
        public void CompareTracksMovedParagraphsAsMoves() {
            string[] source = { "Moved paragraph with several words.", "First kept paragraph.", "Second kept paragraph." };
            string[] target = { "First kept paragraph.", "Second kept paragraph.", "Moved paragraph with several words." };
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_move.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                foreach (string text in source) doc.AddParagraph(text);
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_move.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                foreach (string text in target) doc.AddParagraph(text);
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using (WordDocument compared = WordDocument.Load(outputPath)) {
                Body body = WordPartXml.Body(compared);
                Assert.Empty(body.Descendants<DeletedRun>());
                Assert.Empty(body.Descendants<InsertedRun>());
                Assert.Equal(source[0], Assert.Single(body.Descendants<MoveFromRun>()).InnerText);
                Assert.Equal(source[0], Assert.Single(body.Descendants<MoveToRun>()).InnerText);
                Assert.Equal(
                    Assert.Single(body.Descendants<MoveFromRangeStart>()).Name!.Value,
                    Assert.Single(body.Descendants<MoveToRangeStart>()).Name!.Value);
            }

            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(target, WordPartXml.Body(accepted).Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
            }

            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(source, WordPartXml.Body(rejected).Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
            }

            string unmovedPath = Path.ChangeExtension(targetPath, ".unmoved.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, unmovedPath, new WordComparisonOptions { DetectMoves = false });
            using (WordDocument compared = WordDocument.Load(unmovedPath)) {
                Body body = WordPartXml.Body(compared);
                Assert.Empty(body.Descendants<MoveFromRun>());
                Assert.Empty(body.Descendants<MoveToRun>());
            }
        }

        [Theory]
        [InlineData("Title|Item|First detail|Item|Second detail|End", "Title|Item|Second detail|End")]
        [InlineData("Keep|Retired", "Keep|New")]
        [InlineData("Keep|Retired|End", "Keep|New|End")]
        [InlineData("Keep|Retired paragraph", "Keep|First addition|Second addition|Third addition")]
        public void CompareRoundTripsDeletedAndInsertedParagraphs(string sourceTexts, string targetTexts) {
            string[] source = sourceTexts.Split('|');
            string[] target = targetTexts.Split('|');
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_source_rows_{source.Length}_{target[1].Length}.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                foreach (string text in source) doc.AddParagraph(text);
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, $"compare_target_rows_{source.Length}_{target[1].Length}.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                foreach (string text in target) doc.AddParagraph(text);
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(target, WordPartXml.Body(accepted).Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
            }

            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(source, WordPartXml.Body(rejected).Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
            }
        }

        /// <summary>
        /// Accepts or rejects every change and checks the first paragraph's text, its only hyperlink's address and a run
        /// that must keep its formatting.
        /// </summary>
        [Fact]
        public void CompareTracksSimpleFieldInstructionsWithTheirResults() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_simple_field.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordPartXml.EditBody(doc, body => body.Append(new Paragraph(
                    new Run(new Text("By ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new SimpleField(new Run(new Text("Alice"))) { Instruction = " AUTHOR " })));
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_simple_field.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordPartXml.EditBody(doc, body => body.Append(new Paragraph(
                    new Run(new Text("Named ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new SimpleField(new Run(new Text("Report"))) { Instruction = " TITLE " })));
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            // Resolving the change leaves only that side's field, so updating fields can't bring the other one back.
            foreach (bool accept in new[] { true, false }) {
                using WordDocument resolved = WordDocument.Load(outputPath);
                if (accept) resolved.AcceptRevisions();
                else resolved.RejectRevisions();
                Body body = WordPartXml.Body(resolved);
                string instructions = string.Concat(body.Descendants<SimpleField>().Select(field => field.Instruction?.Value)
                    .Concat(body.Descendants<FieldCode>().Select(code => code.Text)));
                Assert.Equal(accept ? "TITLE" : "AUTHOR", instructions.Trim());
                Assert.Equal(accept ? "Named Report" : "By Alice", body.Elements<Paragraph>().First().InnerText.Replace(instructions, string.Empty));
            }
        }

        [Fact]
        public void CompareTracksAnAddedFootnoteReferenceWithItsParagraphChange() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_note_added_before.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("The figure is final.");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_note_added_before.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("The figure is draft.").AddFootnote("Checked later.");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Empty(WordPartXml.Body(rejected).Descendants<FootnoteReference>());
            }
            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Single(WordPartXml.Body(accepted).Descendants<FootnoteReference>());
            }
        }

        [Fact]
        public void CompareKeepsARenumberedFootnoteReferenceWhenItsNoteIsUnchanged() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_renumbered_note.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Intro.").AddFootnote("Removed note.");
                doc.AddParagraph("The figure is final.").AddFootnote("Shared note.");
                doc.Save();
            }

            // The shared note gets a lower id once the first note is gone.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_renumbered_note.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Intro.");
                doc.AddParagraph("The figure is draft.").AddFootnote("Shared note.");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            foreach (bool accept in new[] { true, false }) {
                using WordDocument resolved = WordDocument.Load(outputPath);
                if (accept) resolved.AcceptRevisions();
                else resolved.RejectRevisions();
                Paragraph figure = WordPartXml.Body(resolved).Elements<Paragraph>().Single(paragraph => paragraph.InnerText.Contains("The figure is"));
                Assert.Single(figure.Descendants<FootnoteReference>());
            }
        }

        [Fact]
        public void CompareKeepsAFootnoteReferenceWhenOnlyItsNoteTextChanged() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_changed_note.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("The figure is final.").AddFootnote("Checked in March.");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_changed_note.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("The figure is draft.").AddFootnote("Checked in April.");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            Paragraph figure = WordPartXml.Body(rejected).Elements<Paragraph>().Single(paragraph => paragraph.InnerText.Contains("The figure is"));
            Assert.Equal("The figure is final.", figure.InnerText);
            Assert.Single(figure.Descendants<FootnoteReference>());
        }

        [Fact]
        public void CompareKeepsTheOriginalNoteReferenceWhenANoteIsAddedBeforeIt() {
            // Notes pair in order, so rejecting restores the original note's text into the first note; the paragraph
            // must keep the reference to that note, not the one that held the original text before the comparison.
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_note_added_before.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = doc.AddParagraph("Alpha");
                paragraph.AddFootnote("Original note.");
                paragraph.AddText(" beta");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_note_added_before.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                WordParagraph paragraph = doc.AddParagraph("Alpha");
                paragraph.AddFootnote("Added note.");
                paragraph.AddFootnote("Original note.");
                paragraph.AddText(" gamma");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            Paragraph alpha = WordPartXml.Body(rejected).Elements<Paragraph>().Single(paragraph => paragraph.InnerText.StartsWith("Alpha", StringComparison.Ordinal));
            Assert.Equal("Alpha beta", alpha.InnerText);
            long id = Assert.Single(alpha.Descendants<FootnoteReference>()).Id!.Value;
            Assert.Equal("Original note.", WordPartXml.Footnotes(rejected)!.Elements<Footnote>().Single(note => note.Id?.Value == id).InnerText.Trim());
        }

        [Fact]
        public void CompareRestoresADeletedContentControlWithItsProperties() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_deleted_control.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Intro");
                WordParagraph client = doc.AddParagraph("Client: ");
                client.AddStructuredDocumentTag("Contoso", "Client", "ClientName");
                client.AddText(" approved");
                doc.Save();
            }

            // The paragraph changes and loses the control, so its source content goes in as a deleted copy.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_deleted_control.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Intro");
                doc.AddParagraph("Client: pending approval");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            SdtRun control = Assert.Single(WordPartXml.Body(rejected).Descendants<SdtRun>());
            Assert.Equal("ClientName", control.SdtProperties!.GetFirstChild<Tag>()!.Val!.Value);
            Assert.Equal("Client", control.SdtProperties!.GetFirstChild<SdtAlias>()!.Val!.Value);
            Assert.Equal("Contoso", control.InnerText);
            Assert.Contains(WordPartXml.Body(rejected).Elements<Paragraph>(), paragraph => paragraph.InnerText == "Client: Contoso approved");
        }

        [Theory]
        [InlineData(true, false)]
        [InlineData(false, false)]
        [InlineData(true, true)]
        [InlineData(false, true)]
        public void CompareKeepsADeletedControlBindingOnlyWhenTheTargetHasItsData(bool targetHasData, bool inChangedParagraph) {
            const string storeItemId = "{33333333-4444-5555-6666-777777777777}";
            const string schemaUri = "urn:officeimo:test:client";
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_source_bound_control_{targetHasData}_{inChangedParagraph}.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                AddClientCustomXmlPart(doc, storeItemId, schemaUri, "Alice");
                doc.AddParagraph("Intro");
                SdtBlock bound = CreateBoundClientContentControl(storeItemId, schemaUri, "Alice");
                if (inChangedParagraph) {
                    // A run control in a paragraph that changes: its source content goes in as a deleted copy.
                    var run = new SdtRun(bound.SdtProperties!.CloneNode(true), new SdtContentRun(new Run(new Text("Alice"))));
                    WordPartXml.EditBody(doc, body => body.Append(new Paragraph(new Run(new Text("Client: ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }), run, new Run(new Text(" approved") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }))));
                } else {
                    WordPartXml.EditBody(doc, body => body.Append(bound));
                }
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, $"compare_target_bound_control_{targetHasData}_{inChangedParagraph}.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                if (targetHasData) AddClientCustomXmlPart(doc, storeItemId, schemaUri, "Alice");
                doc.AddParagraph("Intro");
                if (inChangedParagraph) doc.AddParagraph("Client: pending approval");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            SdtProperties properties = Assert.Single(WordPartXml.Body(rejected).Descendants<SdtProperties>());
            Assert.Equal("Client.Name", properties.GetFirstChild<Tag>()!.Val!.Value);
            DataBinding? binding = properties.GetFirstChild<DataBinding>();
            if (targetHasData) {
                Assert.Equal(storeItemId, binding?.StoreItemId?.Value);
            } else {
                Assert.Null(binding);
            }
        }

        [Fact]
        public void CompareLeavesCharacterStylesOutOfWordRedlinesWhenRunStyleIdsAreIgnored() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_ignored_run_style.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Alpha beta").CharacterStyleId = "ReviewMark";
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_ignored_run_style.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Alpha gamma").CharacterStyleId = "DraftMark";
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { CompareRunStyleIds = false });

            using (WordDocument compared = WordDocument.Load(outputPath)) {
                Assert.Empty(WordPartXml.Body(compared).Descendants<RunPropertiesChange>());
            }
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal("Alpha beta", WordPartXml.Body(rejected).Elements<Paragraph>().First().InnerText);
            }
        }

        private static readonly string[] KeptParagraphs = { "First paragraph stays in place", "Second paragraph stays in place", "Third paragraph stays in place" };

        [Fact]
        public void CompareTracksAnInsertedPictureBeforeAMovedPicture() {
            string alpha = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string beta = Path.Combine(_directoryWithImages, "Kulek.jpg");
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_moved_picture.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Alpha caption for the moved picture").AddImage(alpha, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                foreach (string text in KeptParagraphs) doc.AddParagraph(text);
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_moved_picture.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                foreach (string text in KeptParagraphs) doc.AddParagraph(text);
                doc.AddParagraph("Beta caption for the new picture").AddImage(beta, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                doc.AddParagraph("Alpha caption for the moved picture").AddImage(alpha, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Paragraph[] paragraphs = WordPartXml.Body(rejected).Elements<Paragraph>().Where(paragraph => paragraph.InnerText.Length > 0).ToArray();
                Assert.Equal(new[] { "Alpha caption for the moved picture" }.Concat(KeptParagraphs), paragraphs.Select(paragraph => paragraph.InnerText));
                Assert.Single(paragraphs[0].Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.Single(WordPartXml.Body(rejected).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
            }
            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(2, WordPartXml.Body(accepted).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Count());
            }
        }

        [Fact]
        public void CompareKeepsTheStyleOfADeletedParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_source_deleted_heading.docx");
            using (WordDocument doc = WordDocument.Create(sourcePath)) {
                doc.AddParagraph("Intro");
                doc.AddParagraph("Old heading").Style = WordParagraphStyle.Heading1;
                doc.AddParagraph("Body text");
                doc.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_target_deleted_heading.docx");
            using (WordDocument doc = WordDocument.Create(targetPath)) {
                doc.AddParagraph("Intro");
                doc.AddParagraph("Body text");
                doc.Save();
            }

            string outputPath = Path.ChangeExtension(targetPath, ".compared.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            WordParagraph heading = Assert.Single(rejected.Paragraphs, paragraph => paragraph.Text == "Old heading");
            Assert.Equal(WordParagraphStyle.Heading1, heading.Style);
        }

        private static void AssertResolvedParagraph(string comparedPath, bool accept, string text, string hyperlinkAddress, Func<Run, bool> formattedRun) {
            byte[] bytes;
            using (WordDocument document = WordDocument.Load(comparedPath)) {
                if (accept) document.AcceptRevisions();
                else document.RejectRevisions();
                bytes = document.ToBytes();
            }

            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(new MemoryStream(bytes), false);
            var mainPart = package.MainDocumentPart!;
            Paragraph paragraph = mainPart.Document.Body!.Elements<Paragraph>().First();
            Assert.Equal(text, paragraph.InnerText);
            Hyperlink hyperlink = Assert.Single(paragraph.Elements<Hyperlink>(), link => link.Descendants<Text>().Any());
            Assert.Equal(new Uri(hyperlinkAddress), mainPart.HyperlinkRelationships.Single(relationship => relationship.Id == hyperlink.Id!.Value).Uri);
            Assert.Contains(paragraph.Descendants<Run>(), run => formattedRun(run));
        }

        /// <summary>Accepting every change gives the target's paragraph text and rejecting every change the source's.</summary>
        private static void AssertTrackedChangesRoundTrip(string comparedPath, string sourceText, string targetText) {
            using (WordDocument accepted = WordDocument.Load(comparedPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(targetText, WordPartXml.Body(accepted).Elements<Paragraph>().First().InnerText);
            }

            using (WordDocument rejected = WordDocument.Load(comparedPath)) {
                rejected.RejectRevisions();
                Assert.Equal(sourceText, WordPartXml.Body(rejected).Elements<Paragraph>().First().InnerText);
            }
        }
    }
}
