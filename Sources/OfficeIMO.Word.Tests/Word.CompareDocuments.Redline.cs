using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CompareStructureCreatesRedlineDocumentWithTrackedChangesAndReport() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Status: Draft");
                document.AddParagraph("Remove this clause.");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Status: Approved");
                document.AddParagraph("Add this clause.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.Report,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 28, 12, 0, 0, DateTimeKind.Utc)
                });

            Assert.True(File.Exists(outputPath));
            Assert.True(result.HasChanges);
            Assert.Contains(result.Findings, finding => finding.SourceText == "Status: Draft" && finding.TargetText == "Status: Approved");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Assert.Contains(body.Descendants<InsertedRun>(), run => run.InnerText == "Status: Approved" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(body.Descendants<DeletedRun>(), run => run.InnerText == "Status: Draft" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(body.Descendants<DeletedRun>(), run => run.Descendants<DeletedText>().Any(text => text.Text == "Status: Draft"));
            Assert.DoesNotContain(body.Descendants<DeletedRun>(), run => run.Descendants<Text>().Any(text => text.Text == "Status: Draft"));
            Assert.Contains(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline"));
            Assert.Contains(redline.Paragraphs, paragraph => paragraph.Text.Contains("Tracked Changes"));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureRedlineRejectsOutputPathsThatOverwriteInputs() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_output_alias_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Source text");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_output_alias_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Target text");
                document.Save();
            }

            InvalidOperationException sourceException = Assert.Throws<InvalidOperationException>(() =>
                WordDocumentComparer.Compare(sourcePath, targetPath, sourcePath, new WordComparisonOptions { OutputMode = WordComparisonOutputMode.Report }));
            Assert.Contains("source document", sourceException.Message, StringComparison.OrdinalIgnoreCase);

            InvalidOperationException targetException = Assert.Throws<InvalidOperationException>(() =>
                WordDocumentComparer.Compare(
                    sourcePath,
                    targetPath,
                    targetPath,
                    new WordComparisonOptions { OutputMode = WordComparisonOutputMode.TrackedChanges }));
            Assert.Contains("target document", targetException.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void CompareStructureRedlineCanKeepFeatureFindingsReportOnly() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_feature_policy_source.docx");
            CreateDocumentWithSimpleField(sourcePath, " AUTHOR ", "Same result");
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_feature_policy_target.docx");
            CreateDocumentWithSimpleField(targetPath, " TITLE ", "Same result");

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_feature_policy_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.Report,
                    TrackFeatureFindings = false
                });

            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.Field);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Assert.DoesNotContain(body.Descendants<InsertedRun>(), run => run.InnerText.Contains("TITLE", StringComparison.Ordinal));
            Assert.DoesNotContain(body.Descendants<DeletedRun>(), run => run.InnerText.Contains("AUTHOR", StringComparison.Ordinal));
            Assert.Contains(redline.Paragraphs, paragraph => paragraph.Text.Contains("Field", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedFootnoteParagraphAfterInsertedNote() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_note_deleted_paragraph_stable_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Stable footnote anchor").AddFootnote("Stable footnote body");
                document.Save();
            }

            SetReferencedFootnoteIds(sourcePath, 10);
            AppendParagraphToFootnote(sourcePath, 10, "Deleted stable footnote paragraph");

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_note_deleted_paragraph_stable_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Inserted footnote anchor").AddFootnote("Inserted footnote body");
                document.AddParagraph("Stable footnote anchor").AddFootnote("Stable footnote body");
                document.Save();
            }

            SetReferencedFootnoteIds(targetPath, 9, 10);

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_note_deleted_paragraph_stable_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.SourceText == "Deleted stable footnote paragraph");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Footnotes footnotes = WordPartXml.Footnotes(redline)!;
            Footnote insertedFootnote = footnotes.Elements<Footnote>().First(item => item.Id?.Value == 9);
            Footnote stableFootnote = footnotes.Elements<Footnote>().First(item => item.Id?.Value == 10);

            Assert.DoesNotContain(insertedFootnote.Descendants<DeletedRun>(), run => run.InnerText == "Deleted stable footnote paragraph");
            Assert.Contains(stableFootnote.Descendants<DeletedRun>(), run => run.InnerText == "Deleted stable footnote paragraph" && run.Author?.Value == "OfficeIMO Tests");
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedFootnoteImageAfterInsertedNote() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_note_deleted_image_stable_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Stable footnote anchor").AddFootnote("Stable footnote body");
                document.Save();
            }

            SetReferencedFootnoteIds(sourcePath, 10);
            AppendImageToFootnote(sourcePath, 10, Path.Combine(_directoryWithImages, "EvotecLogo.png"));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_note_deleted_image_stable_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Inserted footnote anchor").AddFootnote("Inserted footnote body");
                document.AddParagraph("Stable footnote anchor").AddFootnote("Stable footnote body");
                document.Save();
            }

            SetReferencedFootnoteIds(targetPath, 9, 10);

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_note_deleted_image_stable_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Footnotes footnotes = WordPartXml.Footnotes(redline)!;
            Footnote insertedFootnote = footnotes.Elements<Footnote>().First(item => item.Id?.Value == 9);
            Footnote stableFootnote = footnotes.Elements<Footnote>().First(item => item.Id?.Value == 10);

            Assert.DoesNotContain(insertedFootnote.Descendants<DeletedRun>(), ContainsImageMarkup);
            Assert.Contains(stableFootnote.Descendants<DeletedRun>(), run =>
                run.Author?.Value == "OfficeIMO Tests" &&
                ContainsImageMarkup(run));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedRowAfterEarlierDeletedTable() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_row_after_deleted_table_source.docx");
            CreateDocumentWithTables(
                sourcePath,
                CreateComparisonTable(new[] { "Earlier deleted table" }),
                CreateComparisonTable(new[] { "Stable B" }, new[] { "Deleted B row" }));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_row_after_deleted_table_target.docx");
            CreateDocumentWithTables(
                targetPath,
                CreateComparisonTable(new[] { "Stable B" }));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_row_after_deleted_table_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableRow &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.SourceText == "Deleted B row");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Table redlinedTable = Assert.Single(WordPartXml.Body(redline).Elements<Table>(), table => table.InnerText.Contains("Stable B", StringComparison.Ordinal));
            Assert.Contains(redlinedTable.Descendants<DeletedRun>(), run => run.InnerText == "Deleted B row");
            Assert.DoesNotContain(redlinedTable.Descendants<DeletedRun>(), run => run.InnerText == "Earlier deleted table");
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForRowContentControlsWithoutClearingSiblingCells() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_row_sdt_siblings_source.docx");
            CreateDocumentWithTables(sourcePath, CreateTableWithRowContentControl("Source client", "Keep sibling"));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_row_sdt_siblings_target.docx");
            CreateDocumentWithTables(targetPath, CreateTableWithRowContentControl("Target client", "Keep sibling"));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_row_sdt_siblings_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.ContentControl &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            SdtRow rowControl = Assert.Single(WordPartXml.Body(redline).Descendants<SdtRow>());
            TableRow row = Assert.Single(rowControl.Descendants<TableRow>());
            TableCell[] cells = row.Elements<TableCell>().ToArray();

            Assert.Equal(2, cells.Length);
            Assert.Contains(cells[0].Descendants<DeletedRun>(), run => run.InnerText.Contains("Source client", StringComparison.Ordinal));
            Assert.Contains(cells[0].Descendants<InsertedRun>(), run => run.InnerText.Contains("Target client", StringComparison.Ordinal));
            Assert.Contains("Keep sibling", cells[1].InnerText, StringComparison.Ordinal);
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedCellsWhenEarlierTableWasDeleted() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_cell_shifted_table_source.docx");
            CreateDocumentWithTables(
                sourcePath,
                CreateComparisonTable(new[] { "Legacy table", "Remove whole table" }),
                CreateComparisonTable(new[] { "Stable row", "Deleted stable cell", "Keep stable cell" }));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_cell_shifted_table_target.docx");
            CreateDocumentWithTables(
                targetPath,
                CreateComparisonTable(new[] { "Stable row", "Keep stable cell" }));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_cell_shifted_table_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Table stableTable = Assert.Single(WordPartXml.Body(redline).Elements<Table>(), table => table.InnerText.Contains("Stable row", StringComparison.Ordinal));
            Assert.Contains(stableTable.Descendants<DeletedRun>(), run => run.InnerText == "Deleted stable cell");
            Assert.DoesNotContain(stableTable.Descendants<DeletedRun>(), run => run.InnerText.Contains("Legacy table", StringComparison.Ordinal));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForInsertedAndDeletedTablesAtSameOrdinalAcrossParts() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_same_ordinal_table_replace_source.docx");
            CreateDocumentWithTables(sourcePath, CreateComparisonTable(new[] { "Old table", "Source only" }));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_same_ordinal_table_replace_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordPartXml.EditBody(document, body => body.RemoveAllChildren<Paragraph>());
                document.AddParagraph("Target body without tables");
                WordTable headerTable = document.PageSetup.Header.AddTable(1, 2);
                headerTable.Rows[0].Cells[0].Paragraphs[0].Text = "New table";
                headerTable.Rows[0].Cells[1].Paragraphs[0].Text = "Target only";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_same_ordinal_table_replace_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.Table && finding.ChangeKind == WordComparisonChangeKind.Deleted);
            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.Table && finding.ChangeKind == WordComparisonChangeKind.Inserted);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Header header = Assert.Single(WordPartXml.Headers(redline));
            Assert.Contains(body.Descendants<DeletedRun>(), run => run.InnerText.Contains("Old table", StringComparison.Ordinal));
            Assert.Contains(header.Descendants<InsertedRun>(), run => run.InnerText.Contains("New table", StringComparison.Ordinal));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedInlineContentControlsAtTargetGap() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_inline_sdt_gap_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph().Edit(paragraph => paragraph.Append(
                    CreateRunContentControl("Alpha", "A", "Alpha"),
                    CreateRunContentControl("Beta", "B", "Deleted beta"),
                    CreateRunContentControl("Gamma", "C", "Gamma")));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_inline_sdt_gap_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph().Edit(paragraph => paragraph.Append(
                    CreateRunContentControl("Alpha", "A", "Alpha"),
                    CreateRunContentControl("Gamma", "C", "Gamma")));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_inline_sdt_gap_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Paragraph paragraphWithControls = Assert.Single(WordPartXml.Body(redline).Elements<Paragraph>(), paragraph => paragraph.Descendants<SdtRun>().Any());
            SdtRun[] controls = paragraphWithControls.Elements<SdtRun>().ToArray();

            Assert.Equal(new[] { "Alpha", "Deleted beta", "Gamma" }, controls.Select(control => control.InnerText).ToArray());
            Assert.Contains(controls[1].Descendants<DeletedRun>(), run => run.InnerText == "Deleted beta");
        }

        [Fact]
        public void CompareStructureRedlineTracksFeatureFindingsWhenTextFindingsAreDisabled() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_feature_without_text_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                AddNestedRunContentControl(document, "Contoso");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_feature_without_text_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                AddNestedRunContentControl(document, "Fabrikam");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_feature_without_text_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    TrackTextFindings = false,
                    TrackFeatureFindings = true
                });

            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.ContentControl);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            SdtRun innerControl = body.Descendants<SdtRun>().Last();
            Assert.Contains(innerControl.Descendants<InsertedRun>(), run => run.InnerText == "Fabrikam" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(innerControl.Descendants<DeletedRun>(), run => run.InnerText == "Contoso" && run.Author?.Value == "OfficeIMO Tests");
        }

        [Fact]
        public void CompareStructureInPlaceTargetRedlineReportsMetadataOnlyFeatureFindings() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_feature_fallback_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Portal: ").AddHyperlink("Open portal", new Uri("https://example.com/source"));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_feature_fallback_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Portal: ").AddHyperlink("Open portal", new Uri("https://example.com/target"));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_feature_fallback_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    TrackFeatureFindings = true
                });

            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.Hyperlink);

            // The changed hyperlink is tracked where it is; nothing is added to the document.
            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Assert.Single(body.Elements<Paragraph>());
            Assert.Equal("[HYPERLINK \"https://example.com/source\"]Open portal", LinkRevisionText(Assert.Single(body.Descendants<DeletedRun>())));
            Assert.Equal("[HYPERLINK \"https://example.com/target\"]Open portal", LinkRevisionText(Assert.Single(body.Descendants<InsertedRun>())));
            Assert.DoesNotContain(result.Limitations, limitation => limitation.Code == "redline-report-only-findings");
        }

        [Fact]
        public void CompareStructureRedlineCanKeepReviewAndFormattingFindingsReportOnly() {
            string reviewSourcePath = Path.Combine(_directoryWithFiles, "compare_redline_review_policy_source.docx");
            using (WordDocument document = WordDocument.Create(reviewSourcePath)) {
                document.AddParagraph("Review target").AddComment("Source note.", "Alice Reviewer", "AR");
                document.Save();
            }

            string reviewTargetPath = Path.Combine(_directoryWithFiles, "compare_redline_review_policy_target.docx");
            using (WordDocument document = WordDocument.Create(reviewTargetPath)) {
                document.AddParagraph("Review target").AddComment("Target note.", "Alice Reviewer", "AR");
                document.Save();
            }

            string reviewOutputPath = Path.Combine(_directoryWithFiles, "compare_redline_review_policy_output.docx");
            WordComparisonResult reviewResult = WordDocumentComparer.Compare(
                reviewSourcePath,
                reviewTargetPath,
                reviewOutputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.Report,
                    TrackReviewFindings = false
                });
            Assert.Contains(reviewResult.Findings, finding => finding.Scope == WordComparisonScope.Comment);

            using (WordDocument redline = WordDocument.Load(reviewOutputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Body body = WordPartXml.Body(redline);
                Assert.Empty(body.Descendants<InsertedRun>());
                Assert.Empty(body.Descendants<DeletedRun>());
                Assert.Contains(redline.Paragraphs, paragraph => paragraph.Text.Contains("Comment", StringComparison.Ordinal));
            }

            string formatSourcePath = Path.Combine(_directoryWithFiles, "compare_redline_format_policy_source.docx");
            CreateDocumentWithSingleRun(formatSourcePath, bold: false);
            string formatTargetPath = Path.Combine(_directoryWithFiles, "compare_redline_format_policy_target.docx");
            CreateDocumentWithSingleRun(formatTargetPath, bold: true);

            string formatOutputPath = Path.Combine(_directoryWithFiles, "compare_redline_format_policy_output.docx");
            WordComparisonResult formatResult = WordDocumentComparer.Compare(
                formatSourcePath,
                formatTargetPath,
                formatOutputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.Report,
                    TrackFormattingFindings = false
                });
            Assert.Contains(formatResult.Findings, finding =>
                finding.Scope == WordComparisonScope.Run &&
                finding.Message == "Run formatting changed.");

            using (WordDocument redline = WordDocument.Load(formatOutputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Body body = WordPartXml.Body(redline);
                Assert.Empty(body.Descendants<InsertedRun>());
                Assert.Empty(body.Descendants<DeletedRun>());
                Assert.Contains(redline.Paragraphs, paragraph => paragraph.Text.Contains("Run formatting changed.", StringComparison.Ordinal));
            }
        }

        [Fact]
        public void CompareStructureRedlineTracksReviewFindingsWhenFeatureFindingsAreDisabled() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_review_without_feature_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Review target").AddComment("Source note.", "Alice Reviewer", "AR");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_review_without_feature_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Review target").AddComment("Target note.", "Alice Reviewer", "AR");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_review_without_feature_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.Report,
                    TrackFeatureFindings = false,
                    TrackReviewFindings = true
                });

            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.Comment);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Assert.Contains(body.Descendants<InsertedRun>(), run => run.InnerText.Contains("Target note.", StringComparison.Ordinal));
            Assert.Contains(body.Descendants<DeletedRun>(), run => run.InnerText.Contains("Source note.", StringComparison.Ordinal));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForRunFormattingChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_run_format_source.docx");
            CreateDocumentWithSingleRun(sourcePath, bold: false);
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_run_format_target.docx");
            CreateDocumentWithSingleRun(targetPath, bold: true);

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_run_format_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 30, 10, 0, 0, DateTimeKind.Utc)
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Run &&
                finding.Message == "Run formatting changed.");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Assert.Empty(body.Descendants<InsertedRun>());
            Assert.Empty(body.Descendants<DeletedRun>());
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            Run run = body.Descendants<Run>().Single();
            Assert.NotNull(run.RunProperties?.Bold);
            RunPropertiesChange change = Assert.Single(run.RunProperties!.Elements<RunPropertiesChange>());
            Assert.Equal("OfficeIMO Tests", change.Author?.Value);
            Assert.NotNull(change.PreviousRunProperties);
            Assert.Empty(change.PreviousRunProperties!.Elements<Bold>());

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForBodyParagraphChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Quarterly report").Style(WordParagraphStyle.Heading1);
                document.AddParagraph("Status: Draft");
                document.AddParagraph("Closing note.");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Quarterly report").Style(WordParagraphStyle.Heading1);
                document.AddParagraph("Status: Approved");
                document.AddParagraph("Closing note.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 12, 0, 0, DateTimeKind.Utc)
                });

            Assert.True(result.HasChanges);
            Assert.Contains(result.Findings, finding => finding.SourceText == "Status: Draft" && finding.TargetText == "Status: Approved");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));
            Assert.Contains(redline.Paragraphs, paragraph => paragraph.Text.Contains("Quarterly report", StringComparison.Ordinal));
            Assert.Contains(body.Descendants<DeletedRun>(), run => run.InnerText == "Draft" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(body.Descendants<InsertedRun>(), run => run.InnerText == "Approved" && run.Author?.Value == "OfficeIMO Tests");

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedBodyParagraphs() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_deleted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Keep before.");
                document.AddParagraph("Delete this clause.");
                document.AddParagraph("Keep after.");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_deleted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Keep before.");
                document.AddParagraph("Keep after.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_deleted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding => finding.ChangeKind == WordComparisonChangeKind.Deleted && finding.SourceText == "Delete this clause.");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Assert.Contains(body.Descendants<DeletedRun>(), run => run.InnerText == "Delete this clause." && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(redline.Paragraphs, paragraph => paragraph.Text.Contains("Keep before.", StringComparison.Ordinal));
            Assert.Contains(redline.Paragraphs, paragraph => paragraph.Text.Contains("Keep after.", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForHeaderAndFooterParagraphChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_header_footer_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Header.AddParagraph("Classification: Draft");
                document.PageSetup.Footer.AddParagraph("Footer note: Internal");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_header_footer_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Header.AddParagraph("Classification: Final");
                document.PageSetup.Footer.AddParagraph("Footer note: Published");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_header_footer_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 14, 0, 0, DateTimeKind.Utc)
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.SourceText == "Classification: Draft" &&
                finding.TargetText == "Classification: Final");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.SourceText == "Footer note: Internal" &&
                finding.TargetText == "Footer note: Published");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Header header = WordPartXml.Headers(redline).Single();
            Footer footer = WordPartXml.Footers(redline).Single();

            Assert.Contains(header.Descendants<DeletedRun>(), run => run.InnerText == "Draft" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(header.Descendants<InsertedRun>(), run => run.InnerText == "Final" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(footer.Descendants<DeletedRun>(), run => run.InnerText == "Internal" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(footer.Descendants<InsertedRun>(), run => run.InnerText == "Published" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(WordPartXml.Body(redline).Descendants<InsertedRun>(), run => run.InnerText.Contains("Classification", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForHeaderTableCellChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_header_table_cell_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                WordTable table = document.PageSetup.Header.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Classification";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Draft";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_header_table_cell_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                WordTable table = document.PageSetup.Header.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Classification";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Final";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_header_table_cell_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.SourceText == "Draft" &&
                finding.TargetText == "Final");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Header header = WordPartXml.Headers(redline).Single();
            TableCell changedCell = header.Descendants<Table>().Single().Elements<TableRow>().ElementAt(1).Elements<TableCell>().ElementAt(0);
            Assert.Contains(changedCell.Descendants<DeletedRun>(), run => run.InnerText == "Draft" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(changedCell.Descendants<InsertedRun>(), run => run.InnerText == "Final" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(WordPartXml.Body(redline).Descendants<InsertedRun>(), run => run.InnerText == "Final");

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForFooterInsertedTableRows() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footer_table_row_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                WordTable table = document.PageSetup.Footer.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Retention";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footer_table_row_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                WordTable table = document.PageSetup.Footer.AddTable(3, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Escalation";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Support";
                table.Rows[2].Cells[0].Paragraphs[0].Text = "Retention";
                table.Rows[2].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footer_table_row_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableRow &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Escalation | Support");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Footer footer = WordPartXml.Footers(redline).Single();
            TableRow insertedRow = footer.Descendants<Table>().Single().Elements<TableRow>().ElementAt(1);
            Assert.Contains(insertedRow.Elements<TableCell>().ElementAt(0).Descendants<InsertedRun>(), run => run.InnerText == "Escalation" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(insertedRow.Elements<TableCell>().ElementAt(1).Descendants<InsertedRun>(), run => run.InnerText == "Support" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(WordPartXml.Body(redline).Descendants<InsertedRun>(), run => run.InnerText == "Escalation");

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedFooterTables() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footer_table_deleted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                WordTable table = document.PageSetup.Footer.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Legacy";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Operations";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Archive";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Annual";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footer_table_deleted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Footer.AddParagraph("Footer remains.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footer_table_deleted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Table &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.SourceText != null &&
                finding.SourceText.Contains("Legacy", StringComparison.Ordinal));

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Footer footer = WordPartXml.Footers(redline).Single();
            Table deletedTable = Assert.Single(footer.Descendants<Table>());
            Assert.Contains(deletedTable.Descendants<DeletedRun>(), run => run.InnerText == "Legacy" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(deletedTable.Descendants<DeletedRun>(), run => run.InnerText == "Annual" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Empty(body.Descendants<Table>());

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForFootnoteAndEndnoteParagraphChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_notes_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body footnote anchor").AddFootnote("Source footnote text");
                document.AddParagraph("Body endnote anchor").AddEndnote("Source endnote text");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_notes_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body footnote anchor").AddFootnote("Target footnote text");
                document.AddParagraph("Body endnote anchor").AddEndnote("Target endnote text");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_notes_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 15, 0, 0, DateTimeKind.Utc)
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.SourceText == "Source footnote text" &&
                finding.TargetText == "Target footnote text");
            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.SourceText == "Source endnote text" &&
                finding.TargetText == "Target endnote text");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Footnotes footnotes = WordPartXml.Footnotes(redline)!;
            Endnotes endnotes = WordPartXml.Endnotes(redline)!;

            Assert.Contains(footnotes.Descendants<DeletedRun>(), run => run.InnerText == "Source" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(footnotes.Descendants<InsertedRun>(), run => run.InnerText == "Target" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(endnotes.Descendants<DeletedRun>(), run => run.InnerText == "Source" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(endnotes.Descendants<InsertedRun>(), run => run.InnerText == "Target" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(body.Descendants<DeletedRun>(), run => run.InnerText.Contains("footnote", StringComparison.OrdinalIgnoreCase));
            Assert.DoesNotContain(body.Descendants<InsertedRun>(), run => run.InnerText.Contains("endnote", StringComparison.OrdinalIgnoreCase));
            Assert.NotEmpty(body.Descendants<FootnoteReference>());
            Assert.NotEmpty(body.Descendants<EndnoteReference>());

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForFootnoteTableCellChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footnote_table_cell_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body footnote table anchor").AddFootnote("Source footnote table");
                ReplaceLastFootnoteWithTable(document, new[] { "Control", "Owner" }, new[] { "Retention", "Legal" });
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footnote_table_cell_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body footnote table anchor").AddFootnote("Target footnote table");
                ReplaceLastFootnoteWithTable(document, new[] { "Control", "Owner" }, new[] { "Retention", "Compliance" });
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footnote_table_cell_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.SourceText == "Legal" &&
                finding.TargetText == "Compliance");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Footnotes footnotes = WordPartXml.Footnotes(redline)!;
            TableCell changedCell = footnotes.Descendants<Table>().Single().Elements<TableRow>().ElementAt(1).Elements<TableCell>().ElementAt(1);
            Assert.Contains(changedCell.Descendants<DeletedRun>(), run => run.InnerText == "Legal" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(changedCell.Descendants<InsertedRun>(), run => run.InnerText == "Compliance" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(WordPartXml.Body(redline).Descendants<InsertedRun>(), run => run.InnerText == "Compliance");

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForEndnoteInsertedTableRows() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_endnote_table_row_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body endnote table anchor").AddEndnote("Source endnote table");
                ReplaceLastEndnoteWithTable(document, new[] { "Control", "Owner" }, new[] { "Retention", "Legal" });
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_endnote_table_row_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body endnote table anchor").AddEndnote("Target endnote table");
                ReplaceLastEndnoteWithTable(document, new[] { "Control", "Owner" }, new[] { "Escalation", "Support" }, new[] { "Retention", "Legal" });
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_endnote_table_row_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableRow &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Escalation | Support");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Endnotes endnotes = WordPartXml.Endnotes(redline)!;
            TableRow insertedRow = endnotes.Descendants<Table>().Single().Elements<TableRow>().ElementAt(1);
            Assert.Contains(insertedRow.Elements<TableCell>().ElementAt(0).Descendants<InsertedRun>(), run => run.InnerText == "Escalation" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(insertedRow.Elements<TableCell>().ElementAt(1).Descendants<InsertedRun>(), run => run.InnerText == "Support" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(WordPartXml.Body(redline).Descendants<InsertedRun>(), run => run.InnerText == "Escalation");

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedFootnoteTables() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footnote_table_deleted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body deleted footnote table anchor").AddFootnote("Source footnote table");
                ReplaceLastFootnoteWithTable(document, new[] { "Legacy", "Operations" }, new[] { "Archive", "Annual" });
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footnote_table_deleted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body deleted footnote table anchor").AddFootnote("Target footnote without table");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_footnote_table_deleted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Table &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.SourceText != null &&
                finding.SourceText.Contains("Legacy", StringComparison.Ordinal));

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Footnotes footnotes = WordPartXml.Footnotes(redline)!;
            Table deletedTable = Assert.Single(footnotes.Descendants<Table>());
            Assert.Contains(deletedTable.Descendants<DeletedRun>(), run => run.InnerText == "Legacy" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(deletedTable.Descendants<DeletedRun>(), run => run.InnerText == "Annual" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Empty(body.Descendants<Table>());

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForContentControlTextChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_content_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = document.AddParagraph("Client: ");
                paragraph.AddStructuredDocumentTag("Contoso", "Client", "ClientName");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_content_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordParagraph paragraph = document.AddParagraph("Client: ");
                paragraph.AddStructuredDocumentTag("Fabrikam", "Client", "ClientName");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_content_control_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 16, 0, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.ContentControl
                        }
                });

            WordComparisonFinding contentControlFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.ContentControl &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Contains("text=Contoso", contentControlFinding.SourceText, StringComparison.Ordinal);
            Assert.Contains("text=Fabrikam", contentControlFinding.TargetText, StringComparison.Ordinal);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            SdtRun contentControl = Assert.Single(body.Descendants<SdtRun>());
            Assert.Contains(contentControl.Descendants<DeletedRun>(), run => run.InnerText == "Contoso" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(contentControl.Descendants<InsertedRun>(), run => run.InnerText == "Fabrikam" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(body.Descendants<Paragraph>(), paragraph => paragraph.InnerText.Contains("Client: ", StringComparison.Ordinal));
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForTextBoxContentControlTextChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_textbox_content_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                AddTextBoxRunContentControl(document, "Pending");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_textbox_content_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                AddTextBoxRunContentControl(document, "Approved");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_textbox_content_control_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 18, 10, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.ContentControl
                        }
                });

            WordComparisonFinding contentControlFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.ContentControl &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Contains("text-box", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("text=Pending", contentControlFinding.SourceText, StringComparison.Ordinal);
            Assert.Contains("text=Approved", contentControlFinding.TargetText, StringComparison.Ordinal);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            TextBoxContent textBoxContent = Assert.Single(body.Descendants<TextBoxContent>());
            SdtRun contentControl = Assert.Single(textBoxContent.Descendants<SdtRun>());
            Assert.Contains(contentControl.Descendants<DeletedRun>(), run => run.InnerText == "Pending" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(contentControl.Descendants<InsertedRun>(), run => run.InnerText == "Approved" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForTextBoxBlockContentControlTextChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_textbox_block_content_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                AddTextBoxBlockContentControl(document, "Legal review pending");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_textbox_block_content_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                AddTextBoxBlockContentControl(document, "Legal review approved");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_textbox_block_content_control_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 18, 20, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.ContentControl
                        }
                });

            WordComparisonFinding contentControlFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.ContentControl &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Contains("text-box", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("content-control[0]", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("text=Legal review pending", contentControlFinding.SourceText, StringComparison.Ordinal);
            Assert.Contains("text=Legal review approved", contentControlFinding.TargetText, StringComparison.Ordinal);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            TextBoxContent textBoxContent = Assert.Single(body.Descendants<TextBoxContent>());
            SdtBlock contentControl = Assert.Single(textBoxContent.Descendants<SdtBlock>());
            Assert.Contains(contentControl.Descendants<DeletedRun>(), run => run.InnerText == "Legal review pending" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(contentControl.Descendants<InsertedRun>(), run => run.InnerText == "Legal review approved" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForTableContentControlTextChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_content_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable sourceTable = document.AddTable(1, 1);
                sourceTable.Rows[0].Cells[0].Paragraphs[0].AddText("Client: ");
                sourceTable.Rows[0].Cells[0].Paragraphs[0].AddStructuredDocumentTag("Contoso", "Client", "ClientName");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_content_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable targetTable = document.AddTable(1, 1);
                targetTable.Rows[0].Cells[0].Paragraphs[0].AddText("Client: ");
                targetTable.Rows[0].Cells[0].Paragraphs[0].AddStructuredDocumentTag("Fabrikam", "Client", "ClientName");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_content_control_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 16, 30, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.ContentControl
                        }
                });

            WordComparisonFinding contentControlFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.ContentControl &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Contains("table", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("text=Contoso", contentControlFinding.SourceText, StringComparison.Ordinal);
            Assert.Contains("text=Fabrikam", contentControlFinding.TargetText, StringComparison.Ordinal);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Table rawTable = Assert.Single(body.Descendants<Table>());
            TableCell cell = Assert.Single(rawTable.Descendants<TableCell>());
            SdtRun contentControl = Assert.Single(cell.Descendants<SdtRun>());
            Assert.Contains(contentControl.Descendants<DeletedRun>(), run => run.InnerText == "Contoso" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(contentControl.Descendants<InsertedRun>(), run => run.InnerText == "Fabrikam" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(cell.Descendants<Paragraph>(), paragraph => paragraph.InnerText.Contains("Client: ", StringComparison.Ordinal));
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForTableBlockContentControlTextChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_block_content_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable sourceTable = document.AddTable(1, 1);
                ReplaceCellWithBlockContentControl(sourceTable.Rows[0].Cells[0], "Evidence pending");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_block_content_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable targetTable = document.AddTable(1, 1);
                ReplaceCellWithBlockContentControl(targetTable.Rows[0].Cells[0], "Evidence approved");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_block_content_control_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 16, 45, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.ContentControl
                        }
                });

            WordComparisonFinding contentControlFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.ContentControl &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Contains("content-control[0]", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("table", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("text=Evidence pending", contentControlFinding.SourceText, StringComparison.Ordinal);
            Assert.Contains("text=Evidence approved", contentControlFinding.TargetText, StringComparison.Ordinal);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Table rawTable = Assert.Single(body.Descendants<Table>());
            TableCell cell = Assert.Single(rawTable.Descendants<TableCell>());
            SdtBlock contentControl = Assert.Single(cell.Descendants<SdtBlock>());
            Assert.Contains(contentControl.Descendants<DeletedRun>(), run => run.InnerText == "Evidence pending" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(contentControl.Descendants<InsertedRun>(), run => run.InnerText == "Evidence approved" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareKeepsAControlInARemovedRowWhenItsDrawingIsExcluded() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_row_control_without_image");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            Table table = CreateComparisonTable(new[] { "Owner" }, new[] { "Status" });
            var content = new TextBoxContent(new Paragraph(CreateRunContentControl("Status", "Status", "Pending")));
            var shape = new V.Shape(new V.TextBox(content)) { Id = "StatusBox", Style = "width:120pt;height:72pt" };
            table.Elements<TableRow>().Last().Descendants<Paragraph>().Single().Append(new Run(new Picture(shape)));
            CreateDocumentWithTables(source, table);
            CreateDocumentWithTables(target, CreateComparisonTable(new[] { "Owner" }));

            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions { CompareImages = false });

            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var body = rejected.MainDocumentPart!.Document.Body!;
            Assert.Equal("Pending", Assert.Single(body.Descendants<SdtRun>()).InnerText);
            Assert.Empty(body.Descendants<TextBoxContent>());
        }

        [Fact]
        public void CompareKeepsRemovedTableAndBodyControlsInReadingOrder() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_row_control_order");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                using WordDocument document = WordDocument.Create(path);
                var cell = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
                var body = document.AddParagraph();
                if (path == source) {
                    cell.Edit(p => p.Append(CreateRunContentControl("Department", "Dept", "First")));
                    body.Edit(p => p.Append(CreateRunContentControl("Owner", "Name", "Second")));
                }
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions {
                IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.ContentControl }
            });

            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            Assert.Equal(new[] { "First", "Second" },
                rejected.MainDocumentPart!.Document.Body!.Descendants<SdtRun>().Select(control => control.InnerText));
        }

        [Fact]
        public void CompareRestoresCellControlOnlyInItsDeletedRow() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_deleted_row_control");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                using WordDocument document = WordDocument.Create(path);
                WordTable table = document.AddTable(path == source ? 2 : 1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Owner";
                if (path == source) {
                    table.Rows[1].Cells[0].Paragraphs[0].Text = "Finance";
                    WrapCellInCellContentControl(table.Rows[1].Cells[0], "Department");
                }
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output);

            using (WordDocument rejected = WordDocument.Load(output)) {
                rejected.RejectRevisions();
                Body body = WordPartXml.Body(rejected);
                Assert.Equal("OwnerFinance", body.InnerText);
                Table table = Assert.Single(body.Elements<Table>());
                Assert.Equal("Finance", Assert.Single(table.Elements<TableRow>().Last().Descendants<SdtCell>()).InnerText);
            }
            using (WordDocument accepted = WordDocument.Load(output)) {
                accepted.AcceptRevisions();
                Assert.Equal("Owner", WordPartXml.Body(accepted).InnerText);
            }
        }

        [Fact]
        public void CompareRestoresCellControlOnlyInItsDeletedTable() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_deleted_table_control");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument document = WordDocument.Create(source)) {
                document.AddParagraph("Status");
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Owner";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Finance";
                WrapCellInCellContentControl(table.Rows[0].Cells[1], "Department");
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(target)) {
                document.AddParagraph("Status");
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output);

            using (WordDocument rejected = WordDocument.Load(output)) {
                rejected.RejectRevisions();
                Body body = WordPartXml.Body(rejected);
                Assert.Equal("StatusOwnerFinance", body.InnerText);
                Table table = Assert.Single(body.Elements<Table>());
                Assert.Equal("Finance", Assert.Single(table.Descendants<SdtCell>()).InnerText);
            }
            using (WordDocument accepted = WordDocument.Load(output)) {
                accepted.AcceptRevisions();
                Body body = WordPartXml.Body(accepted);
                Assert.Equal("Status", body.InnerText);
                Assert.Empty(body.Elements<Table>());
            }
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForTableCellContentControlTextChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_cell_sdt_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable sourceTable = document.AddTable(1, 1);
                sourceTable.Rows[0].Cells[0].Paragraphs[0].Text = "Cell pending";
                WrapCellInCellContentControl(sourceTable.Rows[0].Cells[0], "CellStatus");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_cell_sdt_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable targetTable = document.AddTable(1, 1);
                targetTable.Rows[0].Cells[0].Paragraphs[0].Text = "Cell approved";
                WrapCellInCellContentControl(targetTable.Rows[0].Cells[0], "CellStatus");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_cell_sdt_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 17, 10, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.ContentControl
                        }
                });

            WordComparisonFinding contentControlFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.ContentControl &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Contains("content-control[0]", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("table", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("text=Cell pending", contentControlFinding.SourceText, StringComparison.Ordinal);
            Assert.Contains("text=Cell approved", contentControlFinding.TargetText, StringComparison.Ordinal);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Table rawTable = Assert.Single(body.Descendants<Table>());
            SdtCell contentControl = Assert.Single(rawTable.Descendants<SdtCell>());
            TableCell cell = Assert.Single(contentControl.Descendants<TableCell>());
            Assert.Contains(cell.Descendants<DeletedRun>(), run => run.InnerText == "Cell pending" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(cell.Descendants<InsertedRun>(), run => run.InnerText == "Cell approved" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForTableRowContentControlTextChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_row_sdt_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable sourceTable = document.AddTable(1, 1);
                sourceTable.Rows[0].Cells[0].Paragraphs[0].Text = "Row pending";
                WrapRowInRowContentControl(sourceTable.Rows[0], "RowStatus");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_row_sdt_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable targetTable = document.AddTable(1, 1);
                targetTable.Rows[0].Cells[0].Paragraphs[0].Text = "Row approved";
                WrapRowInRowContentControl(targetTable.Rows[0], "RowStatus");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_row_sdt_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 17, 20, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.ContentControl
                        }
                });

            WordComparisonFinding contentControlFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.ContentControl &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Contains("content-control[0]", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("table", contentControlFinding.DetailedLocation, StringComparison.Ordinal);
            Assert.Contains("text=Row pending", contentControlFinding.SourceText, StringComparison.Ordinal);
            Assert.Contains("text=Row approved", contentControlFinding.TargetText, StringComparison.Ordinal);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Table rawTable = Assert.Single(body.Descendants<Table>());
            SdtRow contentControl = Assert.Single(rawTable.Descendants<SdtRow>());
            TableRow row = Assert.Single(contentControl.Descendants<TableRow>());
            Assert.Contains(row.Descendants<DeletedRun>(), run => run.InnerText == "Row pending" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(row.Descendants<InsertedRun>(), run => run.InnerText == "Row approved" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForNestedContentControlTextChanges() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_content_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                AddNestedRunContentControl(document, "Contoso");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_content_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                AddNestedRunContentControl(document, "Fabrikam");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_content_control_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 17, 30, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.ContentControl
                        }
                });

            IReadOnlyList<WordComparisonFinding> contentControlFindings = result.Findings
                .Where(finding => finding.Scope == WordComparisonScope.ContentControl &&
                                  finding.ChangeKind == WordComparisonChangeKind.Modified)
                .ToList();
            Assert.True(contentControlFindings.Count >= 2);
            Assert.Contains(contentControlFindings, finding =>
                finding.DetailedLocation.Contains("nested-content-control", StringComparison.Ordinal) &&
                finding.SourceText.Contains("text=Contoso", StringComparison.Ordinal) &&
                finding.TargetText.Contains("text=Fabrikam", StringComparison.Ordinal));

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            SdtRun outerControl = Assert.Single(body.Descendants<SdtRun>(), control => !control.Ancestors<SdtRun>().Any());
            SdtRun innerControl = Assert.Single(outerControl.Descendants<SdtRun>());
            Assert.Contains(outerControl.SdtContentRun!.Elements<Run>(), run => run.InnerText == "Client: ");
            Assert.Contains(innerControl.Descendants<DeletedRun>(), run => run.InnerText == "Contoso" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(innerControl.Descendants<InsertedRun>(), run => run.InnerText == "Fabrikam" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(outerControl.SdtContentRun!.Elements<DeletedRun>(), run => run.InnerText == "Contoso");
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesValidInPlaceTargetRedlineForDeletedBlockControlBeforeRunControl() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_deleted_block_before_run_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordPartXml.EditBody(document, body => body.Append(new SdtBlock(
                    new SdtProperties(new SdtAlias { Val = "Deleted block" }, new Tag { Val = "DeletedBlock" }),
                    new SdtContentBlock(new Paragraph(new Run(new Text("Deleted block value")))))));
                WordPartXml.EditBody(document, body => body.Append(new Paragraph(
                    new Run(new Text("Stable prefix ") { Space = SpaceProcessingModeValues.Preserve }),
                    CreateRunContentControl("Stable run", "StableRun", "Stable value"))));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_deleted_block_before_run_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordPartXml.EditBody(document, body => body.Append(new Paragraph(
                    new Run(new Text("Stable prefix ") { Space = SpaceProcessingModeValues.Preserve }),
                    CreateRunContentControl("Stable run", "StableRun", "Stable value"))));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_deleted_block_before_run_control_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.ContentControl
                        }
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            SdtBlock deletedBlock = Assert.Single(body.Elements<SdtBlock>());
            Assert.Contains(deletedBlock.Descendants<DeletedRun>(), run => run.InnerText == "Deleted block value");
            Paragraph stableParagraph = Assert.Single(body.Elements<Paragraph>());
            Assert.Contains(stableParagraph.Descendants<SdtRun>(), control => control.InnerText == "Stable value");

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureInPlaceParagraphRedlinePreservesNonTextRuns() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_mixed_paragraph_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordPartXml.EditBody(document, body => body.Append(new Paragraph(
                    new Run(new Text("Status: Draft") { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(CreateNonImageDrawing()))));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_mixed_paragraph_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordPartXml.EditBody(document, body => body.Append(new Paragraph(
                    new Run(new Text("Status: Approved") { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(CreateNonImageDrawing()))));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_mixed_paragraph_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Paragraph paragraph = Assert.Single(body.Elements<Paragraph>());
            Assert.Contains(paragraph.Descendants<DeletedRun>(), run => run.InnerText == "Draft");
            Assert.Contains(paragraph.Descendants<InsertedRun>(), run => run.InnerText == "Approved");
            Assert.Single(paragraph.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForInsertedImages() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_inserted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Before image");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_inserted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Before image");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_inserted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 17, 0, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            WordComparisonFinding imageFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted);
            Assert.Equal("image[0]", imageFinding.Location);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            InsertedRun insertedImage = Assert.Single(body.Descendants<InsertedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            Assert.Equal("OfficeIMO Tests", insertedImage.Author?.Value);
            Assert.NotEmpty(insertedImage.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
            Assert.DoesNotContain(body.Elements<Paragraph>().SelectMany(paragraph => paragraph.Elements<Run>()), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureImageRedlineSkipsNonImageDrawingsWhenMappingIndexes() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_non_image_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Before drawing");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_non_image_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Before drawing");
                WordPartXml.EditBody(document, body => body.Append(new Paragraph(new Run(CreateNonImageDrawing()))));
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_non_image_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            InsertedRun insertedImage = Assert.Single(body.Descendants<InsertedRun>(), run => run.Descendants<A.Blip>().Any());
            Assert.Equal("OfficeIMO Tests", insertedImage.Author?.Value);
            Assert.DoesNotContain(body.Descendants<InsertedRun>(), run =>
                run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any() &&
                !run.Descendants<A.Blip>().Any());
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForInsertedImagesInsideTextRuns() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_inserted_shared_run_source.docx");
            CreateInlineImageRunDocument(sourcePath, Path.Combine(_directoryWithImages, "EvotecLogo.png"), includeImage: false);

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_inserted_shared_run_target.docx");
            CreateInlineImageRunDocument(targetPath, Path.Combine(_directoryWithImages, "EvotecLogo.png"), includeImage: true);

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_inserted_shared_run_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Paragraph paragraph = Assert.Single(WordPartXml.Body(redline).Elements<Paragraph>());
            InsertedRun insertedImage = Assert.Single(paragraph.Descendants<InsertedRun>(), run => run.Descendants<A.Blip>().Any());
            Assert.Empty(insertedImage.Descendants<Text>());
            // The picture stays between the words it was added between.
            Assert.Equal("Before ", Assert.IsType<Run>(insertedImage.PreviousSibling()).InnerText);
            Assert.Equal(" after", Assert.IsType<Run>(insertedImage.NextSibling()).InnerText);
            Assert.DoesNotContain(paragraph.Descendants<InsertedRun>(), run => run.InnerText.Contains("Before", StringComparison.Ordinal) || run.InnerText.Contains("after", StringComparison.Ordinal));
        }

        [Theory]
        [InlineData(true, false, "After")]
        [InlineData(false, false, "After")]
        [InlineData(false, false, "After new")]
        [InlineData(false, true, "After revised")]
        public void CompareKeepsDeletedPictureOutsideTextBoxAtAlignedGap(bool leading, bool hasCaption, string editedText) {
            string source = Path.Combine(_directoryWithFiles, $"deleted_picture_box_source_{leading}.docx");
            string target = Path.Combine(_directoryWithFiles, $"deleted_picture_box_target_{leading}.docx");
            string output = Path.Combine(_directoryWithFiles, $"deleted_picture_box_result_{leading}.docx");
            using (WordDocument document = WordDocument.Create(source)) {
                document.AddParagraph("Before");
                if (hasCaption) document.AddParagraph("Caption");
                var illustrated = document.AddParagraph();
                if (!leading) illustrated.Text("After");
                illustrated.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                if (leading) illustrated.Text("After");
                document.AddParagraph("TailSource");
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(target)) {
                document.AddParagraph("Before").AddTextBox("Caption", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                document.AddParagraph(editedText);
                document.AddParagraph("TailTarget");
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Image }
            });

            using WordDocument redline = WordDocument.Load(output, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            DeletedRun picture = Assert.Single(body.Descendants<DeletedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            var after = body.Elements<Paragraph>().Single(p => p.InnerText == editedText);
            var content = after.Elements().Where(e => e is DeletedRun or Run);
            Assert.Same(picture, leading ? content.First() : content.Last());
            Assert.DoesNotContain(picture.Ancestors(), node => node.LocalName == "txbxContent");
        }

        [Fact]
        public void CompareKeepsPicturesInSourceOrderBeforeTextFollowingABox() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_picture_order_after_box");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument document = WordDocument.Create(source)) {
                document.AddParagraph("Before");
                document.AddParagraph("First").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40));
                var second = document.AddParagraph();
                second.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                second.Text("Second");
                document.AddParagraph("Caption");
                document.AddParagraph("After");
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(target)) {
                document.AddParagraph("Before").AddTextBox("Caption", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                document.AddParagraph("After");
                document.Save();
            }

            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Image }
            });

            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var after = rejected.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single(p => p.InnerText == "After");
            var sequence = after.Descendants().Where(e => e is DW.Extent or Text)
                .Select(e => e is DW.Extent extent ? extent.Cx!.Value.ToString() : e.InnerText);
            Assert.Equal(new[] { "381000", "762000", "After" }, sequence);
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedImages() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_deleted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Before image");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_deleted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Before image");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_deleted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 17, 15, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            WordComparisonFinding imageFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted);
            Assert.Equal("image[0]", imageFinding.Location);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            DeletedRun deletedImage = Assert.Single(body.Descendants<DeletedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            Assert.Equal("OfficeIMO Tests", deletedImage.Author?.Value);
            Assert.NotEmpty(deletedImage.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
            Assert.DoesNotContain(body.Descendants<InsertedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            Assert.NotEmpty(WordPartXml.MainPart(redline).Parts(WordPackageView.ImageRelationshipType));
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedImagesInsideSurvivingTextParagraphs() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_deleted_shared_run_source.docx");
            CreateInlineImageRunDocument(sourcePath, Path.Combine(_directoryWithImages, "EvotecLogo.png"), includeImage: true);

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_deleted_shared_run_target.docx");
            CreateInlineImageRunDocument(targetPath, Path.Combine(_directoryWithImages, "EvotecLogo.png"), includeImage: false);

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_deleted_shared_run_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Paragraph paragraph = Assert.Single(WordPartXml.Body(redline).Elements<Paragraph>());
            Assert.Contains(paragraph.Elements<Run>(), run => run.InnerText == "Before  after");
            DeletedRun deletedImage = Assert.Single(paragraph.Descendants<DeletedRun>(), run => run.Descendants<A.Blip>().Any());
            Assert.Empty(deletedImage.Descendants<DeletedText>());
            Assert.DoesNotContain(WordPartXml.Body(redline).Elements<Paragraph>().Skip(1), item => item.Descendants<DeletedRun>().Any(run => run.Descendants<A.Blip>().Any()));
        }

        [Fact]
        public void CompareStructureInPlaceTargetRedlineInsertsDeletedImagesAtAlignedTargetGap() {
            string stableFirstImage = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string deletedImage = Path.Combine(_directoryWithImages, "Kulek.jpg");
            string stableLastImage = Path.Combine(_directoryWithImages, "BackgroundImage.png");
            string insertedImage = Path.Combine(_directoryWithImages, "PrzemyslawKlysAndKulkozaurr.jpg");

            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_deleted_gap_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("A");
                document.AddParagraph().AddImage(stableFirstImage, OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40));
                document.AddParagraph("B");
                document.AddParagraph().AddImage(deletedImage, OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40));
                document.AddParagraph("C");
                document.AddParagraph().AddImage(stableLastImage, OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_deleted_gap_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("X");
                document.AddParagraph().AddImage(insertedImage, OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40));
                document.AddParagraph("A");
                document.AddParagraph().AddImage(stableFirstImage, OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40));
                document.AddParagraph("C");
                document.AddParagraph().AddImage(stableLastImage, OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_deleted_gap_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Paragraph[] paragraphs = WordPartXml.Body(redline).Elements<Paragraph>().ToArray();
            int deletedImageIndex = Array.FindIndex(paragraphs, paragraph => paragraph.Descendants<DeletedRun>().Any(run => run.Descendants<A.Blip>().Any()));
            int firstStableImageIndex = Array.FindIndex(paragraphs, paragraph =>
                paragraph.Descendants<A.Blip>().Any() &&
                !paragraph.Descendants<DeletedRun>().Any() &&
                !paragraph.Descendants<InsertedRun>().Any());
            Paragraph deletedImageParagraph = paragraphs[deletedImageIndex];
            List<OpenXmlElement> descendants = deletedImageParagraph.Descendants<OpenXmlElement>().ToList();
            int deletedRunOrdinal = descendants.FindIndex(element => element is DeletedRun run && run.Descendants<A.Blip>().Any());
            int survivingRunOrdinal = descendants.FindIndex(element =>
                element is Run run &&
                run.Descendants<A.Blip>().Any() &&
                !run.Ancestors<DeletedRun>().Any() &&
                !run.Ancestors<InsertedRun>().Any());

            Assert.True(firstStableImageIndex >= 0);
            Assert.True(deletedImageIndex > firstStableImageIndex);
            Assert.InRange(deletedRunOrdinal, 0, survivingRunOrdinal - 1);
            Assert.DoesNotContain(paragraphs.Take(firstStableImageIndex + 1), paragraph => paragraph.Descendants<DeletedRun>().Any(run => run.Descendants<A.Blip>().Any()));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForChangedImagePayloads() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_changed_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Before image");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_changed_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Before image");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_image_changed_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 17, 30, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            WordComparisonFinding imageFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("Image payload changed.", imageFinding.Message);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            DeletedRun deletedImage = Assert.Single(body.Descendants<DeletedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            InsertedRun insertedImage = Assert.Single(body.Descendants<InsertedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            Assert.Equal("OfficeIMO Tests", deletedImage.Author?.Value);
            Assert.Equal("OfficeIMO Tests", insertedImage.Author?.Value);
            Assert.NotEqual(
                deletedImage.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single().Embed?.Value,
                insertedImage.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single().Embed?.Value);
            // As in Word's compare, the new picture comes before the one it replaces.
            Assert.Same(insertedImage.Parent, deletedImage.Parent);
            Assert.True(insertedImage.Parent!.ChildElements.ToList().IndexOf(insertedImage) < deletedImage.Parent!.ChildElements.ToList().IndexOf(deletedImage));
            Assert.DoesNotContain(body.Elements<Paragraph>().SelectMany(paragraph => paragraph.Elements<Run>()), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            Assert.True(WordPartXml.MainPart(redline).Parts(WordPackageView.ImageRelationshipType).Count() >= 2);
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForInsertedVmlImages() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_vml_image_inserted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Before image");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_vml_image_inserted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Before image");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40), options: new OfficeIMO.Word.WordImageOptions { Vml = true });
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_vml_image_inserted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 17, 45, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            WordComparisonFinding imageFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted);
            Assert.Equal("image[0]", imageFinding.Location);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            InsertedRun insertedImage = Assert.Single(body.Descendants<InsertedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Any());
            Assert.Equal("OfficeIMO Tests", insertedImage.Author?.Value);
            Assert.NotEmpty(insertedImage.Descendants<DocumentFormat.OpenXml.Vml.ImageData>());
            Assert.DoesNotContain(body.Elements<Paragraph>().SelectMany(paragraph => paragraph.Elements<Run>()), run => run.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Any());
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedVmlImages() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_vml_image_deleted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Before image");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40), options: new OfficeIMO.Word.WordImageOptions { Vml = true });
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_vml_image_deleted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Before image");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_vml_image_deleted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 18, 0, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            WordComparisonFinding imageFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted);
            Assert.Equal("image[0]", imageFinding.Location);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            DeletedRun deletedImage = Assert.Single(body.Descendants<DeletedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Any());
            Assert.Equal("OfficeIMO Tests", deletedImage.Author?.Value);
            Assert.NotEmpty(deletedImage.Descendants<DocumentFormat.OpenXml.Vml.ImageData>());
            Assert.DoesNotContain(body.Descendants<InsertedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Any());
            Assert.NotEmpty(WordPartXml.MainPart(redline).Parts(WordPackageView.ImageRelationshipType));
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForChangedVmlImagePayloads() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_vml_image_changed_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Before image");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40), options: new OfficeIMO.Word.WordImageOptions { Vml = true });
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_vml_image_changed_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Before image");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40), options: new OfficeIMO.Word.WordImageOptions { Vml = true });
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_vml_image_changed_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 18, 15, 0, DateTimeKind.Utc),
                    IncludedScopes = new HashSet<WordComparisonScope> {
                            WordComparisonScope.Image
                        }
                });

            WordComparisonFinding imageFinding = Assert.Single(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Image &&
                finding.ChangeKind == WordComparisonChangeKind.Modified);
            Assert.Equal("Image payload changed.", imageFinding.Message);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            DeletedRun deletedImage = Assert.Single(body.Descendants<DeletedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Any());
            InsertedRun insertedImage = Assert.Single(body.Descendants<InsertedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Any());
            Assert.Equal("OfficeIMO Tests", deletedImage.Author?.Value);
            Assert.Equal("OfficeIMO Tests", insertedImage.Author?.Value);
            Assert.NotEqual(
                deletedImage.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Single().RelationshipId?.Value,
                insertedImage.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Single().RelationshipId?.Value);
            Assert.DoesNotContain(body.Elements<Paragraph>().SelectMany(paragraph => paragraph.Elements<Run>()), run => run.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Any());
            Assert.True(WordPartXml.MainPart(redline).Parts(WordPackageView.ImageRelationshipType).Count() >= 2);
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForModifiedTableCells() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Retention";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable table = document.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Retention";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Compliance";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests",
                    RevisionDate = new DateTime(2026, 6, 29, 13, 0, 0, DateTimeKind.Utc)
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.SourceText == "Legal" &&
                finding.TargetText == "Compliance");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            TableCell changedCell = body.Descendants<Table>().First().Elements<TableRow>().ElementAt(1).Elements<TableCell>().ElementAt(1);
            Assert.Contains(changedCell.Descendants<DeletedRun>(), run => run.InnerText == "Legal" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(changedCell.Descendants<InsertedRun>(), run => run.InnerText == "Compliance" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(redline.Paragraphs, paragraph => paragraph.Text.Contains("Word Comparison Redline", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedTableCells() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_deleted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(1, 3);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Name";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Deprecated";
                table.Rows[0].Cells[1].Edit(cell => cell.GetFirstChild<TableCellProperties>()!.GridSpan = new GridSpan { Val = 2 });
                table.Rows[0].Cells[2].Paragraphs[0].Text = "Owner";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_deleted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Name";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_deleted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.SourceText == "Deprecated");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            TableRow row = body.Descendants<Table>().First().Elements<TableRow>().First();
            Assert.Equal(3, row.Elements<TableCell>().Count());
            TableCell deletedCell = row.Elements<TableCell>().ElementAt(1);
            Assert.Equal(2, deletedCell.GetFirstChild<TableCellProperties>()?.GridSpan?.Val?.Value);
            Assert.Contains(deletedCell.Descendants<DeletedRun>(), run => run.InnerText == "Deprecated" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(row.Elements<TableCell>().ElementAt(2).InnerText, "Owner", StringComparison.Ordinal);

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CompareStructureKeepsTheMatchedBlankBeforeADeletedCell(bool continuation) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_matched_blank_" + continuation);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            Table original = CreateComparisonTable(new[] { "A", "", "D", "Z" });
            Table revised = CreateComparisonTable(new[] { "X", "A", "", "Z" });
            if (continuation) {
                foreach (Table table in new[] { original, revised }) {
                    var rowCells = table.Descendants<TableCell>().ToList();
                    int column = rowCells.FindIndex(cell => cell.InnerText == "");
                    var heading = new TableRow(rowCells.Select((_, index) => new TableCell(
                        new TableCellProperties(), new Paragraph(new Run(new Text("Heading " + index))))));
                    heading.Elements<TableCell>().ElementAt(column).TableCellProperties!.Append(new VerticalMerge { Val = MergedCellValues.Restart });
                    table.InsertBefore(heading, table.GetFirstChild<TableRow>());
                    rowCells[column].PrependChild(new TableCellProperties(new VerticalMerge()));
                }
            }
            CreateDocumentWithTables(source, original);
            CreateDocumentWithTables(target, revised);

            WordDocumentComparer.Compare(source, target, output, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.TableCell }
            });

            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var cells = rejected.MainDocumentPart!.Document.Body!.Descendants<TableCell>();
            Assert.Equal(new[] { "A", "", "D", "Z" }, cells.Select(c => c.InnerText).SkipWhile(text => text != "A"));
        }

        [Fact]
        public void CompareStructureRestoresDeletedCellsAroundANestedTable() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_deleted_cells_nested_table");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            var original = CreateComparisonTable(new[] { "D", "A", "P", "B", "X", "C" });
            original.Descendants<TableCell>().ElementAt(2).Append(CreateComparisonTable(new[] { "Nested" }), new Paragraph());
            CreateDocumentWithTables(source, original);
            CreateDocumentWithTables(target, CreateComparisonTable(new[] { "A", "B", "C" }));

            WordDocumentComparer.Compare(source, target, output);

            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var cells = rejected.MainDocumentPart!.Document.Body!.Elements<Table>().Single()
                .Elements<TableRow>().Single().Elements<TableCell>().ToList();
            Assert.Equal(new[] { "D", "A", "PNested", "B", "X", "C" }, cells.Select(cell => cell.InnerText));
            Assert.Equal("Nested", Assert.Single(cells[2].Elements<Table>()).InnerText);
        }

        [Fact]
        public void CompareStructureRejectsEditedCellsInOrderAfterAnEmptyCellIsRemoved() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_row_without_empty_label");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            CreateDocumentWithTables(source, CreateComparisonTable(new[] { "", "Autumn", "Spring", "Summer" }));
            CreateDocumentWithTables(target, CreateComparisonTable(new[] { "Portfolio:", "Minister for State Development" }));

            WordDocumentComparer.Compare(source, target, output);

            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var cells = rejected.MainDocumentPart!.Document.Body!.Descendants<TableCell>();
            Assert.Equal(new[] { "Autumn", "Spring", "Summer" }, cells.Select(cell => cell.InnerText).Where(text => text.Length > 0));
        }

        [Fact]
        public void CompareStructureInPlaceTargetRedlineInsertsDeletedCellsAtAlignedTargetGap() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_cell_deleted_gap_source.docx");
            CreateDocumentWithTables(sourcePath, CreateComparisonTable(new[] { "A", "B", "C" }));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_cell_deleted_gap_target.docx");
            CreateDocumentWithTables(targetPath, CreateComparisonTable(new[] { "X", "A", "C" }));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_cell_deleted_gap_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            TableRow row = Assert.Single(WordPartXml.Body(redline).Elements<Table>()).Elements<TableRow>().Single();
            string[] cellTexts = row.Elements<TableCell>().Select(cell => cell.InnerText).ToArray();

            Assert.Equal(new[] { "X", "A", "B", "C" }, cellTexts);
            Assert.Contains(row.Elements<TableCell>().ElementAt(2).Descendants<DeletedRun>(), run => run.InnerText == "B");
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForInsertedTableCells() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_inserted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Name";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_inserted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable table = document.AddTable(1, 3);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Name";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Priority";
                table.Rows[0].Cells[2].Paragraphs[0].Text = "Owner";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_inserted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Priority");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            TableRow row = body.Descendants<Table>().First().Elements<TableRow>().First();
            Assert.Equal(3, row.Elements<TableCell>().Count());
            Assert.Contains(row.Elements<TableCell>().ElementAt(1).Descendants<InsertedRun>(), run => run.InnerText == "Priority" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(row.Elements<TableCell>().ElementAt(2).InnerText, "Owner", StringComparison.Ordinal);

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForInsertedTableRows() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_row_inserted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Retention";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_row_inserted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable table = document.AddTable(3, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Escalation";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Support";
                table.Rows[2].Cells[0].Paragraphs[0].Text = "Retention";
                table.Rows[2].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_row_inserted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableRow &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText == "Escalation | Support");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            TableRow insertedRow = body.Descendants<Table>().First().Elements<TableRow>().ElementAt(1);
            Assert.Contains(insertedRow.Elements<TableCell>().ElementAt(0).Descendants<InsertedRun>(), run => run.InnerText == "Escalation" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(insertedRow.Elements<TableCell>().ElementAt(1).Descendants<InsertedRun>(), run => run.InnerText == "Support" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains("Retention", body.Descendants<Table>().First().Elements<TableRow>().ElementAt(2).InnerText, StringComparison.Ordinal);

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedTableRows() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_row_deleted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(3, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Legacy";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Operations";
                table.Rows[2].Cells[0].Paragraphs[0].Text = "Retention";
                table.Rows[2].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_row_deleted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable table = document.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Retention";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_row_deleted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableRow &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.SourceText == "Legacy | Operations");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            TableRow deletedRow = body.Descendants<Table>().First().Elements<TableRow>().ElementAt(1);
            Assert.Contains(deletedRow.Elements<TableCell>().ElementAt(0).Descendants<DeletedRun>(), run => run.InnerText == "Legacy" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(deletedRow.Elements<TableCell>().ElementAt(1).Descendants<DeletedRun>(), run => run.InnerText == "Operations" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains("Retention", body.Descendants<Table>().First().Elements<TableRow>().ElementAt(2).InnerText, StringComparison.Ordinal);

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureInPlaceTargetRedlineInsertsDeletedRowsAtAlignedTargetGap() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_row_deleted_gap_source.docx");
            CreateDocumentWithTables(sourcePath, CreateComparisonTable(new[] { "A" }, new[] { "B" }, new[] { "C" }));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_row_deleted_gap_target.docx");
            CreateDocumentWithTables(targetPath, CreateComparisonTable(new[] { "X" }, new[] { "A" }, new[] { "C" }));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_row_deleted_gap_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Table table = Assert.Single(WordPartXml.Body(redline).Elements<Table>());
            string[] rowTexts = table.Elements<TableRow>().Select(row => row.InnerText).ToArray();

            Assert.Equal(new[] { "X", "A", "B", "C" }, rowTexts);
            Assert.Contains(table.Elements<TableRow>().ElementAt(2).Descendants<DeletedRun>(), run => run.InnerText == "B");
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForInsertedTables() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_inserted_whole_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Controls");
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_inserted_whole_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Controls");
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                WordTable inserted = document.AddTable(2, 2);
                inserted.Rows[0].Cells[0].Paragraphs[0].Text = "Escalation";
                inserted.Rows[0].Cells[1].Paragraphs[0].Text = "Support";
                inserted.Rows[1].Cells[0].Paragraphs[0].Text = "Review";
                inserted.Rows[1].Cells[1].Paragraphs[0].Text = "Quarterly";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_inserted_whole_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Table &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.TargetText != null &&
                finding.TargetText.Contains("Escalation", StringComparison.Ordinal));

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Table insertedTable = body.Descendants<Table>().ElementAt(1);
            Assert.Contains(insertedTable.Descendants<InsertedRun>(), run => run.InnerText == "Escalation" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(insertedTable.Descendants<InsertedRun>(), run => run.InnerText == "Quarterly" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(insertedTable.Descendants<DeletedRun>(), run => run.InnerText.Contains("Escalation", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedTables() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_deleted_whole_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Controls");
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                WordTable deleted = document.AddTable(2, 2);
                deleted.Rows[0].Cells[0].Paragraphs[0].Text = "Legacy";
                deleted.Rows[0].Cells[1].Paragraphs[0].Text = "Operations";
                deleted.Rows[1].Cells[0].Paragraphs[0].Text = "Archive";
                deleted.Rows[1].Cells[1].Paragraphs[0].Text = "Annual";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_deleted_whole_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Controls");
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_table_deleted_whole_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Table &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.SourceText != null &&
                finding.SourceText.Contains("Legacy", StringComparison.Ordinal));

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Assert.Equal(2, body.Descendants<Table>().Count());
            Table deletedTable = body.Descendants<Table>().ElementAt(1);
            Assert.Contains(deletedTable.Descendants<DeletedRun>(), run => run.InnerText == "Legacy" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(deletedTable.Descendants<DeletedRun>(), run => run.InnerText == "Annual" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(deletedTable.Descendants<InsertedRun>(), run => run.InnerText.Contains("Legacy", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForInsertedNestedTables() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_inserted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable outer = document.AddTable(1, 1);
                outer.Rows[0].Cells[0].Paragraphs[0].Text = "Nested controls";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_inserted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable outer = document.AddTable(1, 1);
                outer.Rows[0].Cells[0].Paragraphs[0].Text = "Nested controls";
                WordTable nested = outer.Rows[0].Cells[0].AddTable(2, 2);
                nested.Rows[0].Cells[0].Paragraphs[0].Text = "Escalation";
                nested.Rows[0].Cells[1].Paragraphs[0].Text = "Support";
                nested.Rows[1].Cells[0].Paragraphs[0].Text = "Review";
                nested.Rows[1].Cells[1].Paragraphs[0].Text = "Quarterly";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_inserted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Table &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                finding.Location == "table[1]" &&
                finding.TargetText != null &&
                finding.TargetText.Contains("Escalation", StringComparison.Ordinal));

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Table outerTable = Assert.Single(body.Elements<Table>());
            TableCell outerCell = Assert.Single(outerTable.Elements<TableRow>().Single().Elements<TableCell>());
            Table insertedNestedTable = Assert.Single(outerCell.Elements<Table>());
            Assert.Contains(outerCell.Elements<Paragraph>(), paragraph => paragraph.InnerText == "Nested controls");
            Assert.Contains(insertedNestedTable.Descendants<InsertedRun>(), run => run.InnerText == "Escalation" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(insertedNestedTable.Descendants<InsertedRun>(), run => run.InnerText == "Quarterly" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(insertedNestedTable.Descendants<DeletedRun>(), run => run.InnerText.Contains("Escalation", StringComparison.Ordinal));
            Assert.DoesNotContain(body.Elements<Table>().Skip(1), table => table.InnerText.Contains("Escalation", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForModifiedNestedTableCells() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_cell_modified_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable outer = document.AddTable(1, 1);
                outer.Rows[0].Cells[0].Paragraphs[0].Text = "Nested controls";
                WordTable nested = outer.Rows[0].Cells[0].AddTable(2, 2);
                nested.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                nested.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                nested.Rows[1].Cells[0].Paragraphs[0].Text = "Retention";
                nested.Rows[1].Cells[1].Paragraphs[0].Text = "Legal";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_cell_modified_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable outer = document.AddTable(1, 1);
                outer.Rows[0].Cells[0].Paragraphs[0].Text = "Nested controls";
                WordTable nested = outer.Rows[0].Cells[0].AddTable(2, 2);
                nested.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
                nested.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
                nested.Rows[1].Cells[0].Paragraphs[0].Text = "Retention";
                nested.Rows[1].Cells[1].Paragraphs[0].Text = "Compliance";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_cell_modified_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.TableCell &&
                finding.ChangeKind == WordComparisonChangeKind.Modified &&
                finding.Location == "table[1]/row[1]/cell[1]" &&
                finding.SourceText == "Legal" &&
                finding.TargetText == "Compliance");

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Table outerTable = Assert.Single(body.Elements<Table>());
            TableCell outerCell = Assert.Single(outerTable.Elements<TableRow>().Single().Elements<TableCell>());
            Table nestedTable = Assert.Single(outerCell.Elements<Table>());
            TableCell changedNestedCell = nestedTable.Elements<TableRow>().ElementAt(1).Elements<TableCell>().ElementAt(1);
            Assert.Contains(outerCell.Elements<Paragraph>(), paragraph => paragraph.InnerText == "Nested controls");
            Assert.Contains(changedNestedCell.Descendants<DeletedRun>(), run => run.InnerText == "Legal" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(changedNestedCell.Descendants<InsertedRun>(), run => run.InnerText == "Compliance" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(body.Elements<Table>().Skip(1), table => table.InnerText.Contains("Compliance", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedNestedTables() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_deleted_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable outer = document.AddTable(1, 1);
                outer.Rows[0].Cells[0].Paragraphs[0].Text = "Nested controls";
                WordTable nested = outer.Rows[0].Cells[0].AddTable(2, 2);
                nested.Rows[0].Cells[0].Paragraphs[0].Text = "Legacy";
                nested.Rows[0].Cells[1].Paragraphs[0].Text = "Operations";
                nested.Rows[1].Cells[0].Paragraphs[0].Text = "Archive";
                nested.Rows[1].Cells[1].Paragraphs[0].Text = "Annual";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_deleted_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable outer = document.AddTable(1, 1);
                outer.Rows[0].Cells[0].Paragraphs[0].Text = "Nested controls";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_deleted_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            Assert.Contains(result.Findings, finding =>
                finding.Scope == WordComparisonScope.Table &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                finding.Location == "table[1]" &&
                finding.SourceText != null &&
                finding.SourceText.Contains("Legacy", StringComparison.Ordinal));

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Table outerTable = Assert.Single(body.Elements<Table>());
            TableCell outerCell = Assert.Single(outerTable.Elements<TableRow>().Single().Elements<TableCell>());
            Table deletedNestedTable = Assert.Single(outerCell.Elements<Table>());
            Assert.Contains(outerCell.Elements<Paragraph>(), paragraph => paragraph.InnerText == "Nested controls");
            Assert.Contains(deletedNestedTable.Descendants<DeletedRun>(), run => run.InnerText == "Legacy" && run.Author?.Value == "OfficeIMO Tests");
            Assert.Contains(deletedNestedTable.Descendants<DeletedRun>(), run => run.InnerText == "Annual" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(deletedNestedTable.Descendants<InsertedRun>(), run => run.InnerText.Contains("Legacy", StringComparison.Ordinal));
            Assert.DoesNotContain(body.Elements<Table>().Skip(1), table => table.InnerText.Contains("Legacy", StringComparison.Ordinal));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureCreatesInPlaceTargetRedlineForDeletedNestedTablesAfterParentCellDrift() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_deleted_cell_drift_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable outer = document.AddTable(2, 3);
                outer.Rows[0].Cells[0].Paragraphs[0].Text = "Opening";
                outer.Rows[0].Cells[1].Paragraphs[0].Text = "Stable";
                outer.Rows[0].Cells[2].Paragraphs[0].Text = "Route";
                outer.Rows[1].Cells[0].Paragraphs[0].Text = "Before";
                outer.Rows[1].Cells[1].Paragraphs[0].Text = "Nested owner";
                outer.Rows[1].Cells[2].Paragraphs[0].Text = "After";
                WordTable nested = outer.Rows[1].Cells[1].AddTable(1, 1);
                nested.Rows[0].Cells[0].Paragraphs[0].Text = "Retired matrix";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_deleted_cell_drift_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable outer = document.AddTable(3, 4);
                outer.Rows[0].Cells[0].Paragraphs[0].Text = "Inserted row";
                outer.Rows[1].Cells[0].Paragraphs[0].Text = "Opening";
                outer.Rows[1].Cells[1].Paragraphs[0].Text = "Stable";
                outer.Rows[1].Cells[2].Paragraphs[0].Text = "Inserted cell";
                outer.Rows[1].Cells[3].Paragraphs[0].Text = "Route";
                outer.Rows[2].Cells[0].Paragraphs[0].Text = "Before";
                outer.Rows[2].Cells[1].Paragraphs[0].Text = "Inserted cell";
                outer.Rows[2].Cells[2].Paragraphs[0].Text = "Nested owner";
                outer.Rows[2].Cells[3].Paragraphs[0].Text = "After";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inplace_nested_table_deleted_cell_drift_output.docx");
            WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                outputPath,
                new WordComparisonOptions {
                    OutputMode = WordComparisonOutputMode.TrackedChanges,
                    RevisionAuthor = "OfficeIMO Tests"
                });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            Table outerTable = Assert.Single(body.Elements<Table>());
            TableRow mappedRow = outerTable.Elements<TableRow>().ElementAt(2);
            TableCell mappedCell = mappedRow.Elements<TableCell>().ElementAt(2);
            Table deletedNestedTable = Assert.Single(mappedCell.Elements<Table>());
            Assert.Contains(deletedNestedTable.Descendants<DeletedRun>(), run => run.InnerText == "Retired matrix" && run.Author?.Value == "OfficeIMO Tests");
            Assert.DoesNotContain(mappedRow.Elements<TableCell>().ElementAt(1).Elements<Table>(), table => table.InnerText.Contains("Retired matrix", StringComparison.Ordinal));
            Assert.DoesNotContain(mappedRow.Elements<TableCell>().ElementAt(3).Elements<Table>(), table => table.InnerText.Contains("Retired matrix", StringComparison.Ordinal));
        }

        private static void WrapCellInCellContentControl(WordTableCell cell, string alias) {
            int index = cell.Parent.Cells.ToList().FindIndex(candidate => candidate.CellNode.Equals(cell.CellNode));
            Assert.True(index >= 0);
            cell.Parent.Edit(row => {
                TableCell target = row.Elements<TableCell>().ElementAt(index);
                var contentControl = new SdtCell(
                    new SdtProperties(new SdtAlias { Val = alias }),
                    new SdtContentCell((TableCell)target.CloneNode(true)));

                target.InsertBeforeSelf(contentControl);
                target.Remove();
            });
        }

        private static void WrapRowInRowContentControl(WordTableRow row, string alias) {
            OfficeXmlNode target = row.RowNode;
            var control = new SdtRow(new SdtProperties(new SdtAlias { Val = alias }), new SdtContentRow());
            OfficeXmlNode inserted = target.Parent.InsertBefore(WordNodeXml.Node(control), target);
            inserted.WChild("sdtContent").Append(target.Clone());
            target.Remove();
        }

        private static void CreateDocumentWithTables(string path, params Table[] tables) {
            using WordDocument document = WordDocument.Create(path);
            WordPartXml.EditBody(document, body => {
                body.RemoveAllChildren<Paragraph>();
                foreach (Table table in tables) body.Append(table);
            });

            document.Save();
        }

        private static Table CreateComparisonTable(params string[][] rows) {
            var table = new Table(
                new TableProperties(
                    new TableWidth {
                        Width = "0",
                        Type = TableWidthUnitValues.Auto
                    }));

            foreach (string[] rowValues in rows) {
                table.Append(new TableRow(rowValues.Select(CreateComparisonCell).Cast<OpenXmlElement>()));
            }

            return table;
        }

        private static Table CreateTableWithRowContentControl(string firstCellText, string secondCellText) {
            return new Table(
                new TableProperties(
                    new TableWidth {
                        Width = "0",
                        Type = TableWidthUnitValues.Auto
                    }),
                new SdtRow(
                    new SdtProperties(
                        new SdtAlias { Val = "Client row" },
                        new Tag { Val = "ClientRow" }),
                    new SdtContentRow(
                        new TableRow(
                            CreateComparisonCell(firstCellText),
                            CreateComparisonCell(secondCellText)))));
        }

        private static TableCell CreateComparisonCell(string text) {
            return new TableCell(
                new Paragraph(
                    new Run(
                        new Text(text) { Space = SpaceProcessingModeValues.Preserve })));
        }

        private static void CreateInlineImageRunDocument(string path, string imagePath, bool includeImage) {
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("Before  after");
                if (includeImage) {
                    document.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                }

                document.Save();
            }

            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            Body body = wordDocument.MainDocumentPart!.Document.Body!;
            DocumentFormat.OpenXml.Wordprocessing.Drawing? drawing = includeImage
                ? body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().FirstOrDefault()?.CloneNode(true) as DocumentFormat.OpenXml.Wordprocessing.Drawing
                : null;
            body.RemoveAllChildren<Paragraph>();
            var run = new Run(
                new Text("Before ") { Space = SpaceProcessingModeValues.Preserve });
            if (drawing != null) {
                run.Append(drawing);
            }

            run.Append(new Text(" after") { Space = SpaceProcessingModeValues.Preserve });
            body.Append(new Paragraph(run));
            wordDocument.MainDocumentPart.Document.Save();
        }

        private static SdtRun CreateRunContentControl(string alias, string tag, string text) {
            return new SdtRun(
                new SdtProperties(
                    new SdtAlias { Val = alias },
                    new Tag { Val = tag }),
                new SdtContentRun(
                    new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve })));
        }

        private static void AppendImageToFootnote(string path, long footnoteId, string imagePath) {
            using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
            FootnotesPart footnotesPart = document.MainDocumentPart!.FootnotesPart!;
            ImagePart imagePart = footnotesPart.AddImagePart(ImagePartType.Png);
            using (FileStream stream = File.OpenRead(imagePath)) {
                imagePart.FeedData(stream);
            }

            string relationshipId = footnotesPart.GetIdOfPart(imagePart);
            Footnote footnote = footnotesPart.Footnotes!.Elements<Footnote>().First(item => item.Id?.Value == footnoteId);
            footnote.Append(new Paragraph(
                new Run(
                    new Picture(
                        new V.Shape(
                            new V.ImageData { RelationshipId = relationshipId }) {
                            Id = "OfficeIMO_Deleted_Note_Image",
                            Style = "width:24pt;height:24pt"
                        }))));
            footnotesPart.Footnotes.Save();
        }

        private static bool ContainsImageMarkup(DeletedRun run) {
            return run.Descendants<V.ImageData>().Any() ||
                run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any(drawing => drawing.Descendants<A.Blip>().Any());
        }

        private static void AddNestedRunContentControl(WordDocument document, string value) {
            var innerControl = new SdtRun(
                new SdtProperties(
                    new SdtAlias { Val = "Nested value" },
                    new Tag { Val = "NestedValue" }),
                new SdtContentRun(new Run(new Text(value) { Space = SpaceProcessingModeValues.Preserve })));

            var outerControl = new SdtRun(
                new SdtProperties(
                    new SdtAlias { Val = "Nested container" },
                    new Tag { Val = "NestedContainer" }),
                new SdtContentRun(
                    new Run(new Text("Client: ") { Space = SpaceProcessingModeValues.Preserve }),
                    innerControl));

            WordPartXml.EditBody(document, body => body.Append(new Paragraph(outerControl)));
        }

        private static void AddTextBoxRunContentControl(WordDocument document, string value) {
            document.AddTextBox(value);
            WordPartXml.EditBody(document, body => {
                TextBoxContent textBoxContent = body.Descendants<TextBoxContent>().Last();
                Paragraph paragraph = textBoxContent.Elements<Paragraph>().First();
                paragraph.RemoveAllChildren<Run>();
                paragraph.Append(new SdtRun(
                    new SdtProperties(
                        new SdtAlias { Val = "Text box status" },
                        new Tag { Val = "TextBoxStatus" }),
                    new SdtContentRun(new Run(new Text(value) { Space = SpaceProcessingModeValues.Preserve }))));
            });
        }

        private static void AddTextBoxBlockContentControl(WordDocument document, string value) {
            document.AddTextBox(value);
            WordPartXml.EditBody(document, body => {
                TextBoxContent textBoxContent = body.Descendants<TextBoxContent>().Last();
                textBoxContent.RemoveAllChildren();
                textBoxContent.Append(new SdtBlock(
                    new SdtProperties(
                        new SdtAlias { Val = "Text box review status" },
                        new Tag { Val = "TextBoxReviewStatus" }),
                    new SdtContentBlock(
                        new Paragraph(
                            new Run(new Text(value) { Space = SpaceProcessingModeValues.Preserve })))));
            });
        }

        private static void ReplaceLastFootnoteWithTable(WordDocument document, params string[][] rows) {
            WordPartXml.EditFootnotes(document, footnotes => {
                Footnote footnote = footnotes
                    .Elements<Footnote>()
                    .Where(item => item.Type == null || item.Type.Value == FootnoteEndnoteValues.Normal)
                    .Last();
                footnote.RemoveAllChildren();
                footnote.Append(new Paragraph(new Run(new FootnoteReferenceMark())));
                footnote.Append(CreateRawTable(rows));
            });
        }

        private static void ReplaceLastEndnoteWithTable(WordDocument document, params string[][] rows) {
            WordPartXml.EditEndnotes(document, endnotes => {
                Endnote endnote = endnotes
                    .Elements<Endnote>()
                    .Where(item => item.Type == null || item.Type.Value == FootnoteEndnoteValues.Normal)
                    .Last();
                endnote.RemoveAllChildren();
                endnote.Append(new Paragraph(new Run(new EndnoteReferenceMark())));
                endnote.Append(CreateRawTable(rows));
            });
        }

        private static Table CreateRawTable(params string[][] rows) {
            int columnCount = rows.Length == 0 ? 1 : rows.Max(row => row.Length);
            var table = new Table(
                new TableProperties(new TableWidth { Width = "0", Type = TableWidthUnitValues.Auto }),
                new TableGrid(Enumerable.Range(0, columnCount).Select(_ => new GridColumn { Width = "2400" })));

            foreach (string[] row in rows) {
                var tableRow = new TableRow();
                foreach (string value in row) {
                    tableRow.Append(new TableCell(
                        new TableCellProperties(new TableCellWidth { Width = "2400", Type = TableWidthUnitValues.Dxa }),
                        new Paragraph(new Run(new Text(value) { Space = SpaceProcessingModeValues.Preserve }))));
                }

                table.Append(tableRow);
            }

            return table;
        }

        private static DocumentFormat.OpenXml.Wordprocessing.Drawing CreateNonImageDrawing() {
            return new DocumentFormat.OpenXml.Wordprocessing.Drawing(
                new DW.Inline(
                    new DW.Extent { Cx = 914400L, Cy = 457200L },
                    new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                    new DW.DocProperties { Id = 9001U, Name = "Non-image drawing" },
                    new DW.NonVisualGraphicFrameDrawingProperties(),
                    new A.Graphic(
                        new A.GraphicData(
                            new A.ShapeProperties()) {
                            Uri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                        })));
        }
    }
}
