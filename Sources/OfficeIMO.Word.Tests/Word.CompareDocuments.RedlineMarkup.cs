using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CompareStructureRedlineMarksOnlyThePartOfAWordAfterAnUnderscoreThatChanged() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_underscore_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("file_137.docx");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_underscore_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("file_138.docx");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_underscore_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            // Word's compare treats an underscore as a separator, so only the number changes.
            using var redline = WordprocessingDocument.Open(outputPath, false);
            Paragraph paragraph = redline.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().First();
            Assert.Equal("137", string.Concat(paragraph.Descendants<DeletedText>().Select(text => text.Text)));
            Assert.Equal("138", string.Concat(paragraph.Descendants<InsertedRun>().Select(run => run.InnerText)));
        }

        [Fact]
        public void CompareStructureRedlineShowsReplacementInsertedTextBeforeDeletedText() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_replacement_order_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Increase Indent Demo");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_replacement_order_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Insert Link Demo");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_replacement_order_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Paragraph paragraph = WordPartXml.Body(redline).Elements<Paragraph>().First();
            // The two changed words and the space between them are one replacement, new text first, as Word writes it.
            List<string> pieces = paragraph.ChildElements
                .Where(child => child is InsertedRun or DeletedRun or Run)
                .Select(child => child switch {
                    InsertedRun inserted => "+" + inserted.InnerText,
                    DeletedRun deleted => "-" + string.Concat(deleted.Descendants<DeletedText>().Select(text => text.Text)),
                    _ => "=" + child.InnerText
                })
                .ToList();
            Assert.Equal(new[] { "+Insert Link", "-Increase Indent", "= Demo" }, pieces);

            redline.AcceptRevisions();
            Assert.Equal("Insert Link Demo", string.Concat(redline.Paragraphs.Select(paragraph => paragraph.Text)));
        }

        [Theory]
        [InlineData("Dana Editor", "Dana Editor")]
        [InlineData(null, "Comparison")]
        public void CompareStructureRedlineLabelsChangesWithTheEditedDocumentsLastAuthorByDefault(string? lastModifiedBy, string expectedAuthor) {
            string name = lastModifiedBy == null ? "anonymous" : "named";
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_default_author_{name}_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Draft wording");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_default_author_{name}_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Final wording");
                document.Properties.LastModifiedBy = lastModifiedBy;
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_default_author_{name}_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath);

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            List<string?> authors = body.Descendants<InsertedRun>().Select(run => run.Author?.Value)
                .Concat(body.Descendants<DeletedRun>().Select(run => run.Author?.Value)).ToList();
            Assert.NotEmpty(authors);
            Assert.All(authors, author => Assert.Equal(expectedAuthor, author));
        }

        [Fact]
        public void CompareStructureRedlineKeepsSectionBreakOutOfParagraphPropertyChange() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_section_ppr_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Section one");
                document.PageSetup.Footer.AddParagraph("Source footer");
                document.AddSection();
                document.AddParagraph("Section two");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_section_ppr_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Section one").Alignment = OfficeAlignment.Center;
                document.AddSection();
                document.AddParagraph("Section two");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_section_ppr_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            List<ParagraphPropertiesChange> changes = WordPartXml.Body(redline).Descendants<ParagraphPropertiesChange>().ToList();
            Assert.NotEmpty(changes);
            // The previous properties hold neither a section break nor the source's footer reference.
            Assert.All(changes, change => Assert.DoesNotContain(change.Descendants(), element => element is SectionProperties or FooterReference));

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureRedlineKeepsSectionBreakOfDeletedParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_section_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Cover page");
                document.Sections[0].PageSetup.Header!.AddParagraph("Cover header");
                document.Sections[0].PageSetup.Footer!.AddPageNumber();
                document.AddSection();
                document.AddParagraph("Body text");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_section_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body text");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_section_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                // Like Word, the deleted paragraph that ended the first section keeps its section break, and the cover page
                // shows the deleted header and footer.
                Paragraph deleted = Assert.Single(WordPartXml.Body(redline).Elements<Paragraph>(), paragraph => paragraph.ParagraphProperties?.SectionProperties != null);
                Assert.NotNull(deleted.ParagraphProperties!.ParagraphMarkRunProperties?.GetFirstChild<Deleted>());
                SectionProperties section = deleted.ParagraphProperties.SectionProperties!;
                Assert.Single(section.Elements<HeaderReference>());
                Assert.Single(section.Elements<FooterReference>());
                Assert.Equal(2, redline.Sections.Count);

                var errors = redline.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (WordprocessingDocument package = WordprocessingDocument.Open(outputPath, false)) {
                SectionProperties section = package.MainDocumentPart!.Document.Body!.Descendants<SectionProperties>().First();
                HeaderPart header = (HeaderPart)package.MainDocumentPart.GetPartById(section.GetFirstChild<HeaderReference>()!.Id!.Value!);
                Assert.Equal("Cover header", string.Concat(header.Header.Descendants<DeletedText>().Select(text => text.Text)));
            }

            // Rejecting the deletion gives the source's sections back, with the cover page in its own section.
            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            Assert.Equal(2, rejected.Sections.Count);
            Assert.Contains(rejected.Sections[0].Paragraphs, paragraph => paragraph.Text == "Cover page");

            // Accepting it gives the target's single section.
            using WordDocument accepted = WordDocument.Load(outputPath);
            accepted.AcceptRevisions();
            Assert.Single(accepted.Sections);
            Assert.Equal("Body text", Assert.Single(accepted.Paragraphs).Text);
        }

        [Fact]
        public void CompareRedlineRestoresFieldInsideBookmarkedTableCell() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_bookmarked_cell_field");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddTable(1, 1);
                original.AddParagraph("Notes");
                edited.AddParagraph("Notes");
                original.Save();
                edited.Save();
            }
            const string instruction = " HYPERLINK \"https://example.org/guide\" ";
            using (var package = WordprocessingDocument.Open(source, true)) {
                var cell = package.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Single();
                var paragraph = cell.Elements<Paragraph>().Single();
                paragraph.InsertBeforeSelf(new BookmarkStart { Name = "Guide", Id = "7" });
                paragraph.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(instruction) { Space = SpaceProcessingModeValues.Preserve }),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("Guide link")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
                paragraph.InsertAfterSelf(new BookmarkEnd { Id = "7" });
            }

            WordDocumentComparer.Compare(source, target, output);

            using (var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false)) {
                var cell = Assert.Single(rejected.MainDocumentPart!.Document.Body!.Descendants<TableCell>());
                Assert.Equal("Guide link", string.Concat(cell.Descendants<Text>().Select(text => text.Text)));
                Assert.Equal(instruction, Assert.Single(cell.Descendants<FieldCode>()).Text);
                var start = Assert.Single(cell.Elements<BookmarkStart>());
                Assert.Equal("Guide", start.Name!.Value);
                Assert.Equal(start.Id!.Value, Assert.Single(cell.Elements<BookmarkEnd>()).Id!.Value);
            }
            using var accepted = WordprocessingDocument.Open(ResolveRedline(output, prefix, true), false);
            Assert.Empty(accepted.MainDocumentPart!.Document.Body!.Descendants<Table>());
        }

        [Fact]
        public void CompareStructureRedlineKeepsCommentThreadsOfDeletedTablesWhereTheSourceHadThem() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_table_comment_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Introduction");
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Table note";
                table.Rows[0].Cells[0].Paragraphs[0].AddComment("Comment on table.", "Alice Reviewer", "AR").AddReply("Reply on table.", "Bob Reviewer", "BR");
                document.AddParagraph("Closing");
                document.Save();
            }
            // The comment's range ends after the table, between it and the next paragraph, as Word writes a range over a
            // whole table.
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(sourcePath, true)) {
                Body sourceBody = package.MainDocumentPart!.Document.Body!;
                Table sourceTable = sourceBody.Elements<Table>().Single();
                string parentId = package.MainDocumentPart.WordprocessingCommentsPart!.Comments.Elements<Comment>().First().Id!.Value!;
                CommentRangeEnd end = sourceTable.Descendants<CommentRangeEnd>().Single(marker => marker.Id?.Value == parentId);
                end.Remove();
                sourceTable.InsertAfterSelf(end);
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_table_comment_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Introduction");
                document.AddParagraph("Closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_table_comment_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false);
            Body body = redline.MainDocumentPart!.Document.Body!;
            List<Comment> comments = redline.MainDocumentPart.WordprocessingCommentsPart!.Comments.Elements<Comment>().ToList();
            Comment parent = Assert.Single(comments, comment => comment.InnerText == "Comment on table.");
            Comment reply = Assert.Single(comments, comment => comment.InnerText == "Reply on table.");

            // The range starts in the deleted table's copy and ends right after it, where the source had it.
            Table deletedTable = body.Elements<Table>().Single();
            Assert.Contains(deletedTable.Descendants<CommentRangeStart>(), marker => marker.Id?.Value == parent.Id?.Value);
            Assert.True(deletedTable.NextSibling() is CommentRangeEnd rangeEnd && rangeEnd.Id?.Value == parent.Id?.Value);

            // The reply stays a reply of its comment.
            string ParagraphId(Comment comment) => comment.Elements<Paragraph>().Last().ParagraphId!.Value!;
            var extensions = redline.MainDocumentPart.WordprocessingCommentsExPart!.CommentsEx.Elements<DocumentFormat.OpenXml.Office2013.Word.CommentEx>().ToList();
            DocumentFormat.OpenXml.Office2013.Word.CommentEx replyExtension = Assert.Single(extensions, extension => extension.ParaId?.Value == ParagraphId(reply));
            Assert.Equal(ParagraphId(parent), replyExtension.ParaIdParent?.Value);
        }

        [Fact]
        public void CompareStructureRedlineKeepsTheFormattingOfDeletedTableRows() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_rows_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Introduction");
                WordTable removed = document.AddTable(1, 1);
                WordParagraph thesis = removed.Rows[0].Cells[0].Paragraphs[0];
                thesis.Text = "Positioning thesis";
                thesis.Bold = true;
                thesis.Alignment = OfficeAlignment.Center;
                thesis.AddBreak().AddText("Word provides collaboration.");
                removed.Rows[0].Cells[0].AddParagraph("Boxed").AddTextBox("Boxed note", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                document.AddParagraph("Between");
                WordTable kept = document.AddTable(2, 1);
                kept.Rows[0].Cells[0].Paragraphs[0].Text = "Kept row";
                kept.Rows[1].Cells[0].Paragraphs[0].Text = "Removed row";
                kept.Rows[1].Cells[0].Paragraphs[0].Bold = true;
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_rows_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Introduction");
                document.AddParagraph("Between");
                WordTable kept = document.AddTable(1, 1);
                kept.Rows[0].Cells[0].Paragraphs[0].Text = "Kept row";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_rows_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // As in Word's compare, a deleted row is marked deleted itself, and its paragraphs keep their properties, their
            // run formatting and their line breaks, with deleted paragraph marks.
            using (var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                List<Table> tables = redline.MainDocumentPart!.Document.Body!.Elements<Table>().ToList();
                Assert.Equal(2, tables.Count);
                TableRow[] deletedRows = { tables[0].Elements<TableRow>().Single(), tables[1].Elements<TableRow>().Last() };
                foreach (TableRow row in deletedRows) {
                    Assert.NotNull(row.TableRowProperties?.GetFirstChild<Deleted>());
                    Paragraph paragraph = row.Descendants<Paragraph>().First();
                    Assert.NotNull(paragraph.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Deleted>());
                    Assert.NotNull(((Run)paragraph.Descendants<DeletedText>().First().Parent!).RunProperties?.Bold);
                }
                // Text in a kept text box is deleted text inside a revision too; Word can't open it otherwise.
                Assert.Contains(deletedRows[0].Descendants<DeletedText>(), text => text.Text == "Boxed note");
                Assert.All(deletedRows[0].Descendants<TextBoxContent>().SelectMany(box => box.Descendants<DeletedText>()),
                    text => Assert.NotNull(text.Ancestors().TakeWhile(ancestor => ancestor is not TextBoxContent).OfType<DeletedRun>().FirstOrDefault()));
                Paragraph thesis = deletedRows[0].Descendants<Paragraph>().First();
                Assert.Equal(JustificationValues.Center, thesis.ParagraphProperties!.Justification!.Val!.Value);
                Assert.Single(thesis.Descendants<Break>());
                Assert.Null(tables[1].Elements<TableRow>().First().TableRowProperties?.GetFirstChild<Deleted>());
            }

            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                WordTable table = Assert.Single(accepted.Tables);
                Assert.Equal("Kept row", Assert.Single(table.Rows).Cells[0].Paragraphs[0].Text);
            }

            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(2, rejected.Tables.Count);
                Assert.Equal("Positioning thesis", rejected.Tables[0].Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.True(rejected.Tables[0].Rows[0].Cells[0].Paragraphs[0].Bold);
                Assert.Equal(new[] { "Kept row", "Removed row" }, rejected.Tables[1].Rows.Select(row => row.Cells[0].Paragraphs[0].Text).ToArray());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsRemovedEmptyParagraphsAsDeleted() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_empty_paragraphs_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Opening");
                document.AddParagraph("");
                document.AddParagraph("Removed section");
                document.AddParagraph("");
                document.AddParagraph("Closing");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_empty_paragraphs_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Opening");
                document.AddParagraph("");
                document.AddParagraph("Closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_empty_paragraphs_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The source's second empty paragraph has no counterpart, so it stays as a deleted paragraph, as Word's compare
            // keeps it; the first stands for the target's own.
            using (var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                List<Paragraph> paragraphs = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ToList();
                Assert.Equal(new[] { "Opening", "", "Removed section", "", "Closing" },
                    paragraphs.Select(paragraph => string.Concat(paragraph.Descendants<Text>().Select(text => text.Text)) +
                        string.Concat(paragraph.Descendants<DeletedText>().Select(text => text.Text))).ToArray());
                bool[] deletedMarks = paragraphs.Select(paragraph => paragraph.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Deleted>() != null).ToArray();
                Assert.Equal(new[] { false, false, true, true, false }, deletedMarks);
            }

            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(new[] { "Opening", "", "Closing" }, accepted.Paragraphs.Select(paragraph => paragraph.Text).ToArray());
            }

            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(new[] { "Opening", "", "Removed section", "", "Closing" }, rejected.Paragraphs.Select(paragraph => paragraph.Text).ToArray());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsTextOfRemovedTextBoxesInsideRevisions() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_removed_text_box_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Opening");
                document.AddParagraph("Closing");
                document.Save();
            }
            // A paragraph that holds only a VML text box, as older documents write them.
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(sourcePath, true)) {
                Body sourceBody = package.MainDocumentPart!.Document.Body!;
                sourceBody.Elements<Paragraph>().First().InsertAfterSelf(new Paragraph(
                    "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\">" +
                    "<w:r><w:pict><v:shape id=\"Box1\" type=\"#_x0000_t202\" style=\"position:absolute;width:180pt;height:60pt\"><v:textbox><w:txbxContent>" +
                    "<w:p><w:r><w:t>Boxed note</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>"));
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_text_box_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Opening");
                document.AddParagraph("Closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_text_box_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The text box's text is deleted text inside a revision of its own paragraph: Word can't open deleted text
            // outside one, even when the run holding the text box is deleted.
            using (var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                List<DeletedText> boxed = redline.MainDocumentPart!.Document.Body!.Descendants<TextBoxContent>()
                    .SelectMany(box => box.Descendants<DeletedText>()).ToList();
                Assert.Contains(boxed, text => text.Text == "Boxed note");
                Assert.All(boxed, text => Assert.NotNull(text.Ancestors().TakeWhile(ancestor => ancestor is not TextBoxContent).OfType<DeletedRun>().FirstOrDefault()));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlinePlacesRemovedContentAfterNewContentAroundKeptTablesAndOutsideTextBoxes() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_replaced_block_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Removed opening");
                document.AddParagraph("Boxed").AddTextBox("Shared note", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                document.AddParagraph("Removed before table");
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Metric";
                document.AddParagraph("Removed after table");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_replaced_block_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Figure").AddTextBox("Shared note", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                document.AddParagraph("New summary");
                WordTable table = document.AddTable(2, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Metric";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Revenue";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_replaced_block_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // As in Word's compare, removed text goes in beside a text box, never into it; the new text of a replaced block
            // comes before what it replaced; and removed paragraphs stay on their side of a table both documents have.
            using (var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                Body body = redline.MainDocumentPart!.Document.Body!;
                Assert.DoesNotContain(body.Descendants<TextBoxContent>().SelectMany(box => box.Descendants<DeletedText>()),
                    text => text.Text.StartsWith("Removed", StringComparison.Ordinal));
                string story = string.Concat(body.ChildElements.Select(block => block is Table ? "[table]" : string.Concat(block.Descendants()
                    .Select(item => item is Text text ? text.Text : item is DeletedText deleted ? deleted.Text : string.Empty))));
                int Place(string text) => story.IndexOf(text, StringComparison.Ordinal);
                Assert.True(Place("Removed opening") >= 0 && Place("Removed opening") < Place("Removed before table"));
                Assert.True(Place("New summary") >= 0 && Place("New summary") < Place("Removed before table"));
                Assert.True(Place("Removed before table") < Place("[table]"));
                Assert.True(Place("[table]") < Place("Removed after table"));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineShowsAParagraphSharingOnlyPunctuationAsANewOneAndARemovedOne() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_punctuation_pair_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Intro");
                document.AddParagraph("Avoid intermediate HTML serialisation where possible.");
                document.AddParagraph("tail");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_punctuation_pair_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Intro");
                document.AddParagraph("This document demonstrates very small font size of 8pt.");
                document.AddParagraph("tail");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_punctuation_pair_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // A shared full stop doesn't make the two sentences one edited paragraph.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                List<Paragraph> paragraphs = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ToList();
                Assert.Equal(4, paragraphs.Count);
                Assert.Equal("This document demonstrates very small font size of 8pt.", string.Concat(paragraphs[1].Elements<InsertedRun>().Select(run => run.InnerText)));
                Assert.Empty(paragraphs[1].Elements<DeletedRun>());
                Assert.Equal("Avoid intermediate HTML serialisation where possible.", string.Concat(paragraphs[2].Descendants<DeletedText>().Select(text => text.Text)));
                Assert.Empty(paragraphs[2].Elements<InsertedRun>());
            }

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData("body")]
        [InlineData("body_with_bookmark")]
        [InlineData("header")]
        [InlineData("body_with_comment")]
        public void CompareStructureRedlinePutsTheEditedLastParagraphIntoTheRemovedParagraphAfterIt(string story) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_last_into_removed_{story}_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                Func<string, WordParagraph> add = story == "header" ? document.PageSetup.Header!.AddParagraph : document.AddParagraph;
                if (story == "header") document.AddParagraph("Body");
                add("Kept");
                add("Alpha beta gamma");
                add("Delta epsilon zeta");
                add("Eta theta iota");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_last_into_removed_{story}_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                Func<string, WordParagraph> add = story == "header" ? document.PageSetup.Header!.AddParagraph : document.AddParagraph;
                if (story == "header") document.AddParagraph("Body");
                add("Kept");
                WordParagraph last = add("Small fonts are used in footnotes.");
                if (story == "body_with_bookmark") last.AddBookmark("Fonts");
                if (story == "body_with_comment") last.AddComment("Check the size.", "Ann Reviewer", "AR");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_last_into_removed_{story}_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // As in Word's compare, the new text starts a removed paragraph rather than standing alone in a paragraph whose
            // mark is removed, which rejecting would leave behind empty.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                OpenXmlElement container = story == "header"
                    ? Assert.Single(redline.MainDocumentPart!.HeaderParts, part => part.Header.InnerText.Contains("Kept", StringComparison.Ordinal)).Header
                    : redline.MainDocumentPart!.Document.Body!;
                List<Paragraph> paragraphs = container.Elements<Paragraph>().ToList();
                Paragraph edited = Assert.Single(paragraphs, paragraph => paragraph.Elements<InsertedRun>().Any());
                Assert.StartsWith("Small fonts are used in footnotes.", edited.InnerText, StringComparison.Ordinal);
                Assert.NotEmpty(edited.Descendants<DeletedText>());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsARemovedPictureAfterTheTabBeforeIt() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_picture_after_tab_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = document.AddParagraph();
                paragraph.AddTab();
                paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_after_tab_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph().AddTab();
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_after_tab_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Paragraph last = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Last();
                List<OpenXmlElement> content = last.Descendants().Where(element => element is TabChar || element is DocumentFormat.OpenXml.Wordprocessing.Drawing).ToList();
                Assert.Equal(2, content.Count);
                Assert.IsType<TabChar>(content[0]);
            }

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData("Keep")]
        [InlineData("")]
        public void CompareStructureRedlinePutsPicturesRemovedFromTheStartOfTheLastParagraphInTheirOrder(string lastText) {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_leading_pictures_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = document.AddParagraph();
                paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                paragraph.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(60), OfficeIMO.OfficeLength.Pixels(60));
                paragraph.AddText("Keep");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_leading_pictures_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Title");
                if (lastText.Length == 0) document.AddParagraph(); else document.AddParagraph(lastText);
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_leading_pictures_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Paragraph last = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Last();
                List<long> widths = last.Elements<DeletedRun>().SelectMany(run => run.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent>())
                    .Select(extent => extent.Cx!.Value).ToList();
                Assert.Equal(2, widths.Count);
                Assert.True(widths[0] > widths[1], "The wider first picture should come first.");
            }

            AssertValidRedline(outputPath);

            // Rejecting gives the original paragraph back with its pictures in their order.
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                rejected.Save();
            }
            using (var restored = WordprocessingDocument.Open(outputPath, false)) {
                List<long> widths = restored.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent>()
                    .Select(extent => extent.Cx!.Value).ToList();
                Assert.Equal(2, widths.Count);
                Assert.True(widths[0] > widths[1], "The wider first picture should come first after rejecting.");
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineRestoresAnEmbeddedObjectOnlyInsideItsDeletedRow(bool bookmark) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_removed_row_object_" + bookmark);
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument document = WordDocument.Create(source)) {
                document.AddParagraph("Intro");
                document.AddEmbeddedObject(Path.Combine(_directoryDocuments, "SampleFileExcel.xlsx"), new WordEmbeddedObjectOptions { IconPath = Path.Combine(_directoryDocuments, "SampleExcelIcon.png") });
                document.Save();
            }
            using (var original = WordprocessingDocument.Open(source, true)) {
                var body = original.MainDocumentPart!.Document.Body!;
                var paragraph = body.Elements<Paragraph>().Single(p => p.Descendants<EmbeddedObject>().Any());
                var table = CreateComparisonTable(new[] { "Terms" }, new[] { "Attachment" });
                if (bookmark) {
                    var row = table.Elements<TableRow>().Last();
                    var cell = row.GetFirstChild<TableCell>()!;
                    row.InsertBefore(new BookmarkStart { Name = "Attachment", Id = "37" }, cell);
                    row.InsertBefore(new BookmarkEnd { Id = "37" }, cell);
                }
                paragraph.Remove();
                table.Descendants<TableCell>().Last().Append(paragraph);
                body.InsertAfter(table, body.GetFirstChild<Paragraph>());
            }
            CreateDocumentWithTables(target, CreateComparisonTable(new[] { "Terms" }));

            WordDocumentComparer.Compare(source, target, output);

            using var rejected = WordprocessingDocument.Open(ResolveRedline(output, prefix, false), false);
            var restored = Assert.Single(rejected.MainDocumentPart!.Document.Body!.Descendants<EmbeddedObject>());
            Assert.Equal("Attachment", restored.Ancestors<TableCell>().Single().InnerText);
        }

        [Fact]
        public void CompareStructureRedlineKeepsARemovedEmbeddedObjectWhole() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_removed_object_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Intro");
                document.AddEmbeddedObject(Path.Combine(_directoryDocuments, "SampleFileExcel.xlsx"), new WordEmbeddedObjectOptions { IconPath = Path.Combine(_directoryDocuments, "SampleExcelIcon.png") });
                document.AddParagraph("Closing");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_object_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Intro");
                document.AddParagraph("Closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_object_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The object's picture stays inside its object: a run can't hold the picture's v:imagedata on its own.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Body body = redline.MainDocumentPart!.Document.Body!;
                Assert.DoesNotContain(body.Descendants<Run>(), run => run.ChildElements.Any(child => child.LocalName == "imagedata"));
                Assert.Contains(body.Descendants<DeletedRun>(), run => run.Descendants<EmbeddedObject>().Any());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineLeavesContentControlsOfRemovedHeadersOutOfTheBody() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_removed_header_controls_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                _ = document.PageSetup.Header;
                document.PageSetup.DifferentOddAndEvenPages = true;
                document.PageSetup.DifferentFirstPage = true;
                document.AddParagraph("Body text");
                RequireSectionHeader(document, 0, HeaderFooterValues.First).AddParagraph().AddStructuredDocumentTag("First header control", "First", "FirstTag");
                RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddParagraph().AddStructuredDocumentTag("Odd header control", "Odd", "OddTag");
                RequireSectionHeader(document, 0, HeaderFooterValues.Even).AddParagraph().AddStructuredDocumentTag("Even header control", "Even", "EvenTag");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_header_controls_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body text");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_header_controls_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // Word's compare doesn't show a removed header's content in the body.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Body body = redline.MainDocumentPart!.Document.Body!;
                Assert.DoesNotContain("header control", body.InnerText, StringComparison.Ordinal);
                Assert.Empty(body.Descendants<SdtBlock>().Concat<OpenXmlElement>(body.Descendants<SdtRun>()));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsTheFieldsAndParagraphsOfARemovedTableOfContents() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_removed_toc_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Intro");
                document.AddTableOfContents();
                document.AddParagraph("Chapter").Style = WordParagraphStyle.Heading1;
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_toc_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Intro");
                document.AddParagraph("Chapter").Style = WordParagraphStyle.Heading1;
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_toc_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The removed control keeps its field as a field, so Word shows its result rather than its instruction as text.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                SdtBlock toc = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<SdtBlock>());
                Assert.Contains(toc.Descendants<DeletedFieldCode>(), code => code.Text.Contains("TOC", StringComparison.Ordinal));
                Assert.DoesNotContain(toc.Descendants<DeletedText>(), text => text.Text.Contains("TOC", StringComparison.Ordinal));
                Assert.All(toc.Descendants<Paragraph>(), paragraph => Assert.NotNull(paragraph.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Deleted>()));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineReportsBothDocumentsWhenEachHasReportOnlyFindings() {
            var date = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_report_only_sides_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Budget ").AddInsertedText("approved", "Alice Reviewer", date);
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_report_only_sides_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Budget approved").AddBookmark("Budget");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_report_only_sides_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "Redline Bot" });

            // The source's revision and the target's bookmark are both report-only, so the limitation names both documents.
            WordComparisonLimitation limitation = Assert.Single(result.Limitations, item => item.Code == "redline-report-only-findings");
            Assert.True(limitation.SourceContainsShape);
            Assert.True(limitation.TargetContainsShape);
        }

        [Fact]
        public void CompareStructureRedlineKeepsTheFormattingOfAnInsertedContentControl() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Intro");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Intro");
                document.AddParagraph("Client: ").AddStructuredDocumentTag("Contoso", "Client", "ClientName").Bold = true;
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_control_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The control's own runs stay, tracked as inserted, rather than being rewritten as plain text.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                SdtRun control = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<SdtRun>());
                Run run = Assert.Single(control.Descendants<Run>(), item => item.InnerText == "Contoso");
                Assert.IsType<InsertedRun>(run.Parent);
                Assert.NotNull(run.RunProperties?.Bold);
            }

            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(new[] { "Intro" }, rejected.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length > 0).ToArray());
            }

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareStructureRedlineKeepsTheOriginalDocumentsDefaultsAndCompatibility(bool editedHasSettings) {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_base_formatting_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.Settings.FontSize = OfficeIMO.OfficeLength.Points(10);
                document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
                document.AddParagraph("Kept text");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_base_formatting_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.Settings.FontSize = OfficeIMO.OfficeLength.Points(14);
                document.AddParagraph("Kept text and more");
                document.Save();
            }
            if (!editedHasSettings) {
                using WordprocessingDocument package = WordprocessingDocument.Open(targetPath, true);
                package.MainDocumentPart!.DeletePart(package.MainDocumentPart.DocumentSettingsPart!);
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_base_formatting_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // As in Word's compare, the redline shows the changes in the original document's base formatting.
            using (WordDocument redline = WordDocument.Load(outputPath)) {
                Assert.Equal(10, redline.Settings.FontSize!.Value.ToPoints(), 3);
                Assert.Equal(WordCompatibilityMode.Word2010, redline.CompatibilitySettings.CompatibilityMode);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineTracksAShapeInAnInsertedContentControl() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_control_shape_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Intro");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_control_shape_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Intro");
                document.Save();
            }
            RewriteRedlineTestPart(targetPath, "word/document.xml", xml => xml.Replace("</w:p>", "</w:p><w:sdt><w:sdtPr><w:id w:val=\"7\"/></w:sdtPr><w:sdtContent>" +
                "<w:p><w:r><w:t>Caption</w:t></w:r></w:p><w:p><w:r><w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:50pt;height:20pt\" fillcolor=\"silver\"/></w:pict></w:r></w:p>" +
                "</w:sdtContent></w:sdt>"));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_control_shape_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The shape goes with the caption: both are tracked as inserted, so rejecting removes the whole control.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Run shape = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<Run>(), run => run.GetFirstChild<Picture>() != null);
                Assert.IsType<InsertedRun>(shape.Parent);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineRestoresAPictureReplacedInsideANewContentControl() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Logo: ").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Logo: ").AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(60), OfficeIMO.OfficeLength.Pixels(60));
                document.Save();
            }
            // The new picture sits in a content control the original doesn't have.
            RewriteRedlineTestPart(targetPath, "word/document.xml", xml => xml
                .Replace("<w:drawing>", "</w:r><w:sdt><w:sdtPr><w:id w:val=\"9\"/></w:sdtPr><w:sdtContent><w:r><w:drawing>")
                .Replace("</w:drawing></w:r>", "</w:drawing></w:r></w:sdtContent></w:sdt>"));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_control_picture_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            // Rejecting the changes gives the original picture back, not an empty control.
            string rejectedPath = Path.Combine(_directoryWithFiles, "compare_redline_control_picture_rejected.docx");
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                rejected.Save(rejectedPath);
            }
            using (var restored = WordprocessingDocument.Open(rejectedPath, false)) {
                Body body = restored.MainDocumentPart!.Document.Body!;
                Assert.Equal("Logo: ", body.InnerText);
                long width = Assert.Single(body.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent>()).Cx!.Value;
                Assert.Equal(OfficeIMO.OfficeLength.Pixels(80).ToEmus(), width);
            }
        }

        [Fact]
        public void CompareStructureRedlineUsesTheOriginalsTextSizeWhenTheEditedDocumentHasNoDefaultParagraphStyle() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_carried_default_style_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.Settings.FontSize = OfficeIMO.OfficeLength.Points(10);
                document.AddParagraph("Kept text");
                document.AddParagraph("Removed text");
                document.Save();
            }
            // The removed paragraph names the default style, so the redline carries that style over.
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => xml.Replace(
                "<w:p><w:pPr/><w:r><w:t xml:space=\"preserve\">Removed text", "<w:p><w:pPr><w:pStyle w:val=\"Normal\"/></w:pPr><w:r><w:t xml:space=\"preserve\">Removed text"));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_carried_default_style_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.Settings.FontSize = OfficeIMO.OfficeLength.Points(14);
                document.AddParagraph("Kept text");
                document.Save();
            }
            RewriteRedlineTestPart(targetPath, "word/styles.xml", xml => System.Text.RegularExpressions.Regex.Replace(xml,
                "<w:style w:type=\"paragraph\" w:styleId=\"Normal\" w:default=\"true\">.*?</w:style>", string.Empty));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_carried_default_style_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The original's default style sets nothing of its own, so the missing one doesn't differ from it and the
            // original's defaults show, as in Word.
            Assert.Equal(("20", null), (DefaultStyleLook(outputPath).DefaultSize, DefaultStyleLook(outputPath).Size));

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineTracksTheFieldInstructionOfAnInsertedContentControl() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_field_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Issued ");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_field_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Issued ");
                document.Save();
            }
            RewriteRedlineTestPart(targetPath, "word/document.xml", xml => xml.Replace("</w:r></w:p>",
                "</w:r><w:sdt><w:sdtPr><w:id w:val=\"5\"/></w:sdtPr><w:sdtContent><w:fldSimple w:instr=\" DATE \"><w:r><w:t>1 May</w:t></w:r></w:fldSimple></w:sdtContent></w:sdt></w:p>"));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_control_field_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            // Rejecting removes the field with its result, so updating fields can't bring it back.
            string rejectedPath = Path.Combine(_directoryWithFiles, "compare_redline_control_field_rejected.docx");
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                rejected.Save(rejectedPath);
            }
            using (var restored = WordprocessingDocument.Open(rejectedPath, false)) {
                Body body = restored.MainDocumentPart!.Document.Body!;
                Assert.Empty(body.Descendants<SimpleField>());
                Assert.Empty(body.Descendants<FieldCode>());
                Assert.Equal("Issued ", body.InnerText);
            }
        }

        [Fact]
        public void CompareStructureRedlineTracksTheRowsOfATableInAnInsertedContentControl() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Intro");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Intro");
                document.Save();
            }
            RewriteRedlineTestPart(targetPath, "word/document.xml", xml => xml.Replace("</w:p>", "</w:p><w:sdt><w:sdtPr><w:id w:val=\"6\"/></w:sdtPr><w:sdtContent>" +
                "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Price</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
                "</w:sdtContent></w:sdt>"));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_control_table_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            // The table goes with the control: rejecting removes it rather than leaving an empty table.
            string rejectedPath = Path.Combine(_directoryWithFiles, "compare_redline_control_table_rejected.docx");
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                rejected.Save(rejectedPath);
            }
            using (var restored = WordprocessingDocument.Open(rejectedPath, false)) {
                Body body = restored.MainDocumentPart!.Document.Body!;
                Assert.Empty(body.Descendants<Table>());
                Assert.Equal("Intro", body.InnerText);
            }
        }

        [Fact]
        public void CompareStructureRedlineKeepsATableTheOriginalHadWhenANewContentControlWrapsIt() {
            const string Table = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_existing_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Intro");
                document.Save();
            }
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => xml.Replace("</w:p>", "</w:p>" + Table));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_existing_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Intro");
                document.Save();
            }
            // The edited document wraps the same empty table, with a new caption, in a content control.
            RewriteRedlineTestPart(targetPath, "word/document.xml", xml => xml.Replace("</w:p>", "</w:p><w:sdt><w:sdtPr><w:id w:val=\"8\"/></w:sdtPr><w:sdtContent>" +
                "<w:p><w:r><w:t>Prices</w:t></w:r></w:p>" + Table + "</w:sdtContent></w:sdt>"));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_control_existing_table_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            // Rejecting removes the new caption and keeps the table the original had.
            string rejectedPath = Path.Combine(_directoryWithFiles, "compare_redline_control_existing_table_rejected.docx");
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                rejected.Save(rejectedPath);
            }
            using (var restored = WordprocessingDocument.Open(rejectedPath, false)) {
                Body body = restored.MainDocumentPart!.Document.Body!;
                Assert.Single(body.Descendants<Table>());
                Assert.Equal("Intro", body.InnerText);
            }
        }

        [Fact]
        public void CompareStructureRedlinePreservesSpacingOfInsertedListItems() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_inserted_list_spacing");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph("Introduction");
                    if (path == target) {
                        var list = document.AddList(WordListStyle.Bulleted);
                        list.AddItem("First");
                        list.AddItem("Second");
                        document.AddParagraph("Ordinary").Edit(p => p.ParagraphProperties =
                            new ParagraphProperties(new NumberingProperties(new NumberingId { Val = 0 })));
                    }
                    document.AddParagraph("Conclusion");
                    document.Save();
                }
                using var package = WordprocessingDocument.Open(path, true);
                var main = package.MainDocumentPart!;
                var styles = main.StyleDefinitionsPart!.Styles!;
                styles.RemoveAllChildren<DocDefaults>();
                if (path == source) {
                    styles.PrependChild(new DocDefaults(new ParagraphPropertiesDefault(new ParagraphPropertiesBaseStyle(
                        new SpacingBetweenLines { After = "160", Line = "278", LineRule = LineSpacingRuleValues.Auto }))));
                } else {
                    var second = main.Document.Body!.Elements<Paragraph>().Single(p => p.InnerText == "Second");
                    second.ParagraphProperties!.SpacingBetweenLines = new SpacingBetweenLines { After = "80", Line = "300" };
                }
            }

            WordDocumentComparer.Compare(source, target, output);
            using (var redline = WordprocessingDocument.Open(output, false)) {
                var main = redline.MainDocumentPart!;
                SpacingBetweenLines Spacing(string text) => Assert.IsType<SpacingBetweenLines>(
                    main.Document.Body!.Elements<Paragraph>().Single(p => p.InnerText == text).ParagraphProperties?.SpacingBetweenLines);
                Assert.Null(main.Document.Body!.Elements<Paragraph>().Single(p => p.InnerText == "Ordinary")
                    .ParagraphProperties?.SpacingBetweenLines);
                Assert.Equal(("0", "240", LineSpacingRuleValues.Auto), (Spacing("First").After!.Value, Spacing("First").Line!.Value, Spacing("First").LineRule!.Value));
                Assert.Equal(("80", "300"), (Spacing("Second").After!.Value, Spacing("Second").Line!.Value));
                Assert.Equal("160", main.StyleDefinitionsPart!.Styles!.GetFirstChild<DocDefaults>()!
                    .ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!.SpacingBetweenLines!.After!.Value);
            }
            AssertValidRedline(output);
            Assert.Equal(BodyBlocks(source), BodyBlocks(ResolveRedline(output, prefix, false)));
            Assert.Equal(BodyBlocks(target), BodyBlocks(ResolveRedline(output, prefix, true)));
        }

        [Theory]
        [InlineData("localized id")]
        [InlineData("original language")]
        [InlineData("no default style")]
        public void CompareRedlineShowsTheOriginalsDefaultsInADefaultStyleBothDocumentsDefineAlike(string difference) {
            string prefix = Path.Combine(_directoryWithFiles, "compare_default_style_alike_" + difference.Replace(' ', '_'));
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                using (var document = WordDocument.Create(path)) {
                    document.AddParagraph(path == source ? "Original" : "Edited");
                    document.Save();
                }
                using var package = WordprocessingDocument.Open(path, true);
                var styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                styles.RemoveAllChildren<DocDefaults>();
                var defaults = new RunPropertiesBaseStyle(new RunFonts { Ascii = "Arial" });
                if (path == target) defaults.Append(new FontSize { Val = "22" });
                styles.PrependChild(new DocDefaults(new RunPropertiesDefault(defaults), new ParagraphPropertiesDefault()));
                Style normal = DefaultParagraphStyle(package);
                normal.StyleParagraphProperties?.Remove();
                normal.StyleRunProperties?.Remove();
                if (difference == "original language" && path == source) normal.Append(new StyleRunProperties(new Languages { Val = "en-AU" }));
                if (difference == "no default style" && path == target) styles.RemoveAllChildren<Style>();
            }
            if (difference == "localized id") LocalizeDefaultStyleId(source);

            WordDocumentComparer.Compare(source, target, output);

            using var redline = WordprocessingDocument.Open(output, false);
            Style style = DefaultParagraphStyle(redline);
            Assert.Empty(style.Descendants<FontSize>());
            Assert.Empty(style.Descendants<RunPropertiesChange>());
        }

        [Fact]
        public void CompareRedlineTracksADefaultStyleBasedOnAnotherStyle() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_default_style_base");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                using (var document = WordDocument.Create(path)) {
                    document.AddParagraph(path == source ? "Original" : "Edited");
                    document.Save();
                }
                using var package = WordprocessingDocument.Open(path, true);
                Style normal = DefaultParagraphStyle(package);
                normal.StyleParagraphProperties?.Remove();
                normal.StyleRunProperties?.Remove();
                normal.BasedOn = new BasedOn { Val = path == source ? "PlainBase" : "TypewriterBase" };
                foreach ((string id, string font) in new[] { ("PlainBase", "Arial"), ("TypewriterBase", "Courier New") }) {
                    package.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Append(new Style(new StyleName { Val = id },
                        new StyleRunProperties(new RunFonts { Ascii = font, HighAnsi = font })) { Type = StyleValues.Paragraph, StyleId = id, CustomStyle = true });
                }
            }

            WordDocumentComparer.Compare(source, target, output);

            using var redline = WordprocessingDocument.Open(output, false);
            RunPropertiesChange change = Assert.Single(DefaultParagraphStyle(redline).Descendants<RunPropertiesChange>());
            Assert.Equal("Arial", change.Descendants<RunFonts>().Single().Ascii!.Value);
        }

        [Fact]
        public void CompareRedlineReadsAStyleNamedNormalAsTheDefaultStyle() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_unmarked_normal");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            foreach (string path in new[] { source, target }) {
                using (var document = WordDocument.Create(path)) {
                    document.AddParagraph(path == source ? "Original" : "Edited");
                    document.Save();
                }
                if (path == source) continue;
                using var package = WordprocessingDocument.Open(path, true);
                Style normal = DefaultParagraphStyle(package);
                normal.Default = null;
                normal.StyleRunProperties?.Remove();
                normal.Append(new StyleRunProperties(new RunFonts { Ascii = "Arial" }));
            }

            WordDocumentComparer.Compare(source, target, output);

            using var redline = WordprocessingDocument.Open(output, false);
            Style style = DefaultParagraphStyle(redline);
            Assert.Equal("Arial", style.StyleRunProperties!.RunFonts!.Ascii!.Value);
            Assert.Single(style.Descendants<RunPropertiesChange>());
        }

        private static void LocalizeDefaultStyleId(string path) {
            RewriteRedlineTestPart(path, "word/styles.xml", xml => xml
                .Replace("w:styleId=\"Normal\"", "w:styleId=\"Normalny\"")
                .Replace("<w:basedOn w:val=\"Normal\"", "<w:basedOn w:val=\"Normalny\"")
                .Replace("<w:next w:val=\"Normal\"", "<w:next w:val=\"Normalny\""));
        }

        [Theory]
        [InlineData("same")]
        [InlineData("listed")]
        [InlineData("renamed")]
        [InlineData("localizedId")]
        public void CompareStructureRedlineLeavesOutDefaultsTheOriginalDocumentLacks(string difference) {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_no_defaults_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept text");
                document.Save();
            }
            RewriteRedlineTestPart(sourcePath, "word/styles.xml", xml => System.Text.RegularExpressions.Regex.Replace(xml, "<w:docDefaults>.*?</w:docDefaults>", string.Empty));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_no_defaults_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.Settings.FontSize = OfficeIMO.OfficeLength.Points(14);
                document.AddParagraph("Kept text and more");
                document.Save();
            }
            // Gallery and listing flags don't format text, and Word reads a built-in style's name without case, so a default
            // style that differs only in them still matches.
            if (difference == "localizedId") {
                LocalizeDefaultStyleId(sourcePath);
            } else if (difference == "listed") {
                RewriteRedlineTestPart(targetPath, "word/styles.xml", xml => System.Text.RegularExpressions.Regex.Replace(xml,
                    "(<w:style [^>]*w:styleId=\"Normal\"[^>]*>\\s*<w:name [^>]*/>)", "$1<w:uiPriority w:val=\"1\"/><w:semiHidden/>"));
            } else if (difference == "renamed") {
                RewriteRedlineTestPart(targetPath, "word/styles.xml", xml => System.Text.RegularExpressions.Regex.Replace(xml,
                    "(<w:style [^>]*w:styleId=\"Normal\"[^>]*>\\s*<w:name w:val=\")Normal\"", "$1normal\""));
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_no_defaults_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The default styles match, so the redline takes the original's defaults: here, none.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Assert.Null(redline.MainDocumentPart!.StyleDefinitionsPart!.Styles!.GetFirstChild<DocDefaults>());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineGivesAnOriginalWithoutStylesWordsDefaultDocumentSettings() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_no_styles_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept text");
                document.Save();
            }
            using (WordprocessingDocument source = WordprocessingDocument.Open(sourcePath, true)) {
                source.MainDocumentPart!.DeletePart(source.MainDocumentPart.StyleDefinitionsPart!);
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_no_styles_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.Settings.FontSize = OfficeIMO.OfficeLength.Points(9);
                document.AddParagraph("Kept text and more");
                document.Save();
            }
            RewriteRedlineTestPart(targetPath, "word/styles.xml", xml => System.Text.RegularExpressions.Regex.Replace(xml,
                "<w:pPrDefault>.*?</w:pPrDefault>|<w:pPrDefault/>", "<w:pPrDefault><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault>"));

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_no_styles_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // Word opens an original without styles with its own default document settings, and its compare keeps them.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                DocDefaults defaults = Assert.IsType<DocDefaults>(redline.MainDocumentPart!.StyleDefinitionsPart!.Styles!.GetFirstChild<DocDefaults>());
                RunPropertiesBaseStyle run = defaults.RunPropertiesDefault!.RunPropertiesBaseStyle!;
                Assert.Equal("24", run.FontSize!.Val!.Value);
                Assert.Equal("24", run.FontSizeComplexScript!.Val!.Value);
                SpacingBetweenLines spacing = defaults.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!.SpacingBetweenLines!;
                Assert.Equal(("160", "278", LineSpacingRuleValues.Auto), (spacing.After!.Value, spacing.Line!.Value, spacing.LineRule!.Value));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsOneCopyOfATableInARemovedContentControl() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept before");
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell one";
                table.Rows[0].Cells[0].Paragraphs[0].AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Cell two";
                document.AddParagraph("Kept after");
                document.Save();
            }
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                int start = xml.IndexOf("<w:tbl>", StringComparison.Ordinal);
                int end = xml.IndexOf("</w:tbl>", StringComparison.Ordinal) + "</w:tbl>".Length;
                return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Terms\"/></w:sdtPr><w:sdtContent>" +
                    xml.Substring(start, end - start) + "</w:sdtContent></w:sdt>" + xml.Substring(end);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph("Kept after");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_control_table_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The removed control brings its table back once: the table passes leave the control's own copy alone, and the
            // cell's picture stays in its cell as removed content.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Body body = redline.MainDocumentPart!.Document.Body!;
                Table table = Assert.Single(body.Descendants<Table>());
                Assert.NotNull(table.Ancestors<SdtBlock>().FirstOrDefault());
                Assert.Equal(1, body.Descendants<DeletedText>().Count(text => text.Text.Contains("Cell one")));
                DocumentFormat.OpenXml.Wordprocessing.Drawing picture = Assert.Single(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.Same(table, picture.Ancestors<Table>().First());
                Assert.NotNull(picture.Ancestors<DeletedRun>().FirstOrDefault());
            }

            // Rejecting the changes gives the cell its picture back.
            string rejectedPath = Path.Combine(_directoryWithFiles, "compare_redline_control_table_rejected.docx");
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                rejected.Save(rejectedPath);
            }
            using (var rejected = WordprocessingDocument.Open(rejectedPath, false)) {
                TableCell cell = rejected.MainDocumentPart!.Document.Body!.Descendants<TableCell>().First();
                Assert.Single(cell.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsThePictureOfARemovedControlInsideATableCell() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_cell_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell text";
                WordParagraph figure = table.Rows[0].Cells[0].AddParagraph();
                figure.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                figure.AddText("Figure");
                document.Save();
            }
            // The second cell paragraph, with the picture, goes in a block content control inside the cell.
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                int start = xml.LastIndexOf("<w:p>", xml.IndexOf("<w:drawing>", StringComparison.Ordinal), StringComparison.Ordinal);
                int end = xml.IndexOf("</w:p>", start, StringComparison.Ordinal) + "</w:p>".Length;
                return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Figure\"/></w:sdtPr><w:sdtContent>" +
                    xml.Substring(start, end - start) + "</w:sdtContent></w:sdt>" + xml.Substring(end);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_cell_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell text";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_cell_control_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The control is inside the cell, not the cell inside the control, so the picture still comes back as removed.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                DocumentFormat.OpenXml.Wordprocessing.Drawing picture = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.NotNull(picture.Ancestors<DeletedRun>().FirstOrDefault());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsThePictureOfATextBoxTableInARemovedContentControl() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_textbox_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }
            // The picture's run moves into a table cell of a text box, and the text box paragraph into a block content control.
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                int run = xml.LastIndexOf("<w:r>", xml.IndexOf("<w:drawing>", StringComparison.Ordinal), StringComparison.Ordinal);
                int runEnd = xml.IndexOf("</w:r>", run, StringComparison.Ordinal) + "</w:r>".Length;
                string picture = xml.Substring(run, runEnd - run);
                int start = xml.LastIndexOf("<w:p>", run, StringComparison.Ordinal);
                int end = xml.IndexOf("</w:p>", run, StringComparison.Ordinal) + "</w:p>".Length;
                string textBox = "<w:p><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:200pt;height:100pt\"><v:textbox><w:txbxContent>" +
                    "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>" +
                    "<w:p><w:r><w:t>Boxed cell</w:t></w:r>" + picture + "</w:p></w:tc></w:tr></w:tbl><w:p/></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";
                return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Figure\"/></w:sdtPr><w:sdtContent>" + textBox +
                    "</w:sdtContent></w:sdt>" + xml.Substring(end);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_textbox_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept");
                document.Save();
            }

            foreach (bool compareTables in new[] { true, false }) {
                string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_control_textbox_table_output_{compareTables}.docx");
                var options = new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" };
                if (!compareTables) options.ExcludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Table };
                WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, options);

                // The control's own content doesn't bring back the text box, so the picture still reaches the redline once as
                // removed, in the text-box table's removed copy when tables are compared.
                using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                    Body body = redline.MainDocumentPart!.Document.Body!;
                    DocumentFormat.OpenXml.Wordprocessing.Drawing picture = Assert.Single(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                    Assert.NotNull(picture.Ancestors<DeletedRun>().FirstOrDefault());
                    if (compareTables) {
                        Assert.Contains(body.Descendants<DeletedText>(), text => text.Text.Contains("Boxed cell"));
                        Assert.NotNull(picture.Ancestors<TableCell>().FirstOrDefault());
                    }
                }

                AssertValidRedline(outputPath);
            }
        }

        [Theory]
        [InlineData(false, true)]
        [InlineData(true, true)]
        [InlineData(false, false)]
        [InlineData(true, false)]
        public void CompareStructureRedlineKeepsAPictureRemovedFromAChangedCellMarkedAsRemoved(bool ownParagraph, bool compareParagraphs) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_changed_cell_picture_{ownParagraph}_{compareParagraphs}_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept");
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Old cell text";
                WordParagraph holder = ownParagraph ? table.Rows[0].Cells[0].AddParagraph() : table.Rows[0].Cells[0].Paragraphs[0];
                holder.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Other cell";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_changed_cell_picture_{ownParagraph}_{compareParagraphs}_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept");
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "New cell text";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Other cell";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_changed_cell_picture_{ownParagraph}_{compareParagraphs}_output.docx");
            var options = new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" };
            if (!compareParagraphs) options.ExcludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Paragraph };
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, options);

            // The picture's removal and the cell's new text both show, and the rebuilt cell keeps the picture marked removed.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                DocumentFormat.OpenXml.Wordprocessing.Drawing picture = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.NotNull(picture.Ancestors<DeletedRun>().FirstOrDefault());
                Assert.NotNull(picture.Ancestors<TableCell>().FirstOrDefault());
            }

            AssertValidRedline(outputPath);

            // Accepting every change takes the picture away; rejecting gives it back in its cell.
            foreach (bool accept in new[] { true, false }) {
                string resolvedPath = Path.Combine(_directoryWithFiles, $"compare_redline_changed_cell_picture_{ownParagraph}_{compareParagraphs}_{(accept ? "accepted" : "rejected")}.docx");
                using (WordDocument resolved = WordDocument.Load(outputPath)) {
                    if (accept) resolved.AcceptRevisions(); else resolved.RejectRevisions();
                    resolved.Save(resolvedPath);
                }
                using var package = WordprocessingDocument.Open(resolvedPath, false);
                List<DocumentFormat.OpenXml.Wordprocessing.Drawing> pictures = package.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().ToList();
                if (accept) {
                    Assert.Empty(pictures);
                } else {
                    Assert.NotNull(Assert.Single(pictures).Ancestors<TableCell>().FirstOrDefault());
                }
            }
        }

        [Fact]
        public void CompareStructureRedlineShowsATextBoxTableInARemovedControlTableOnce() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_cell_textbox_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept");
                document.AddParagraph("Removed");
                document.Save();
            }
            // A block content control holds a table whose cell has a text box with a table of its own.
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                const string Grid = "<w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>";
                const string CellProperties = "<w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>";
                string inner = "<w:tbl>" + Grid + "<w:tr><w:tc>" + CellProperties + "<w:p><w:r><w:t>Inner cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
                string textBox = "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:200pt;height:100pt\"><v:textbox><w:txbxContent>" +
                    inner + "<w:p/></w:txbxContent></v:textbox></v:shape></w:pict></w:r>";
                string outer = "<w:tbl>" + Grid + "<w:tr><w:tc>" + CellProperties + "<w:p><w:r><w:t>Outer cell</w:t></w:r>" + textBox + "</w:p></w:tc></w:tr></w:tbl>";
                int start = xml.IndexOf("<w:p>", xml.IndexOf(">Kept<", StringComparison.Ordinal), StringComparison.Ordinal);
                int end = xml.IndexOf("</w:p>", xml.IndexOf(">Removed<", StringComparison.Ordinal), StringComparison.Ordinal) + "</w:p>".Length;
                return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Terms\"/></w:sdtPr><w:sdtContent>" + outer +
                    "</w:sdtContent></w:sdt><w:p/>" + xml.Substring(end);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_cell_textbox_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_control_cell_textbox_table_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The control's table comes back with the text box and its table, so the table pass adds no second copy. The text
            // box is a story of its own, so its removed text carries its own revision.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Body body = redline.MainDocumentPart!.Document.Body!;
                Assert.Equal(1, body.Descendants<Table>().Count(table => table.InnerText.Contains("Inner cell") && !table.Descendants<Table>().Any()));
                DeletedText inner = Assert.Single(body.Descendants<DeletedText>(), text => text.Text == "Inner cell");
                DeletedRun revision = Assert.IsType<DeletedRun>(inner.Parent!.Parent);
                Assert.NotNull(revision.Ancestors<TextBoxContent>().FirstOrDefault());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineShowsATextBoxPictureInARemovedControlTableOnce() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_cell_textbox_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }
            // The picture goes in a text box, in a cell of a table that a block content control holds.
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                int run = xml.LastIndexOf("<w:r>", xml.IndexOf("<w:drawing>", StringComparison.Ordinal), StringComparison.Ordinal);
                int runEnd = xml.IndexOf("</w:r>", run, StringComparison.Ordinal) + "</w:r>".Length;
                string picture = xml.Substring(run, runEnd - run);
                int start = xml.LastIndexOf("<w:p>", run, StringComparison.Ordinal);
                int end = xml.IndexOf("</w:p>", run, StringComparison.Ordinal) + "</w:p>".Length;
                string textBox = "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:200pt;height:100pt\"><v:textbox><w:txbxContent>" +
                    "<w:p>" + picture + "</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>";
                string table = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>" +
                    "<w:p><w:r><w:t>Boxed cell</w:t></w:r>" + textBox + "</w:p></w:tc></w:tr></w:tbl>";
                return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Figure\"/></w:sdtPr><w:sdtContent>" + table +
                    "</w:sdtContent></w:sdt><w:p/>" + xml.Substring(end);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_cell_textbox_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_control_cell_textbox_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The control's table comes back with the text box in its cell, so the picture is in the redline once.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                DocumentFormat.OpenXml.Wordprocessing.Drawing picture = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.NotNull(picture.Ancestors<TableCell>().FirstOrDefault());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsThePictureOfARemovedControlTableInsideAChangedCell() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_cell_control_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell text";
                WordTable inner = table.Rows[0].Cells[0].AddTable(1, 1);
                inner.Rows[0].Cells[0].Paragraphs[0].AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }
            // The inner table goes in a block content control inside the outer cell.
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                int start = xml.IndexOf("<w:tbl>", xml.IndexOf("<w:tbl>", StringComparison.Ordinal) + 1, StringComparison.Ordinal);
                int end = xml.IndexOf("</w:tbl>", start, StringComparison.Ordinal) + "</w:tbl>".Length;
                return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Figure\"/></w:sdtPr><w:sdtContent>" +
                    xml.Substring(start, end - start) + "</w:sdtContent></w:sdt>" + xml.Substring(end);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_cell_control_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell text changed";
                document.Save();
            }

            foreach (bool compareTables in new[] { true, false }) {
                string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_cell_control_table_output_{compareTables}.docx");
                var options = new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" };
                if (!compareTables) options.ExcludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Table };
                WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, options);

                // However the cell is rewritten, the removed picture is in the redline once, in the cell.
                using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                    DocumentFormat.OpenXml.Wordprocessing.Drawing picture = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                    Assert.NotNull(picture.Ancestors<DeletedRun>().FirstOrDefault());
                    Assert.NotNull(picture.Ancestors<TableCell>().FirstOrDefault());
                }

                AssertValidRedline(outputPath);

                // Accepting every change takes the picture away; rejecting gives it back in the outer cell.
                foreach (bool accept in new[] { true, false }) {
                    string resolvedPath = Path.Combine(_directoryWithFiles, $"compare_redline_cell_control_table_{compareTables}_{(accept ? "accepted" : "rejected")}.docx");
                    using (WordDocument resolved = WordDocument.Load(outputPath)) {
                        if (accept) resolved.AcceptRevisions(); else resolved.RejectRevisions();
                        resolved.Save(resolvedPath);
                    }
                    using var package = WordprocessingDocument.Open(resolvedPath, false);
                    List<DocumentFormat.OpenXml.Wordprocessing.Drawing> pictures = package.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().ToList();
                    if (accept) {
                        Assert.Empty(pictures);
                    } else {
                        Assert.NotNull(Assert.Single(pictures).Ancestors<TableCell>().FirstOrDefault());
                    }
                }
            }
        }

        [Fact]
        public void CompareStructureRedlineShowsAReplacedPictureOfARemovedControlTableOnce() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_replaced_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept");
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                int start = xml.IndexOf("<w:tbl>", StringComparison.Ordinal);
                int end = xml.IndexOf("</w:tbl>", StringComparison.Ordinal) + "</w:tbl>".Length;
                return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Figure\"/></w:sdtPr><w:sdtContent>" +
                    xml.Substring(start, end - start) + "</w:sdtContent></w:sdt>" + xml.Substring(end);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_replaced_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept").AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(60), OfficeIMO.OfficeLength.Pixels(60));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_control_replaced_picture_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // Whether or not the two pictures pair as a change, the old one is removed once, in its cell, and the new one is inserted.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                List<DocumentFormat.OpenXml.Wordprocessing.Drawing> pictures = redline.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().ToList();
                DocumentFormat.OpenXml.Wordprocessing.Drawing removed = Assert.Single(pictures, picture => picture.Ancestors<DeletedRun>().Any());
                Assert.NotNull(removed.Ancestors<TableCell>().FirstOrDefault());
                Assert.Single(pictures, picture => picture.Ancestors<InsertedRun>().Any());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsTheFormattingOfANewTable() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_new_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Intro");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_new_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Intro");
                WordTable table = document.AddTable(1, 1);
                WordParagraph cell = table.Rows[0].Cells[0].Paragraphs[0];
                cell.Alignment = OfficeAlignment.Center;
                cell.Text = "Bottom line";
                cell.Bold = true;
                cell.AddBreak();
                cell.AddText("Plain words");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_new_table_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // Like a removed table, a new one keeps its paragraphs as they are, with their content and marks tracked as
            // inserted and every row marked inserted, rather than being rewritten as plain text.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Table table = Assert.Single(redline.MainDocumentPart!.Document.Body!.Elements<Table>());
                TableRow row = Assert.Single(table.Elements<TableRow>());
                Assert.NotNull(row.TableRowProperties?.GetFirstChild<Inserted>());
                Paragraph paragraph = Assert.Single(row.Descendants<Paragraph>());
                Assert.Equal(JustificationValues.Center, paragraph.ParagraphProperties?.Justification?.Val?.Value);
                Assert.NotNull(paragraph.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Inserted>());
                List<Run> runs = paragraph.Descendants<Run>().ToList();
                Assert.All(runs, run => Assert.IsType<InsertedRun>(run.Parent));
                Assert.Contains(runs, run => run.GetFirstChild<Break>() != null);
                Run bold = Assert.Single(runs, run => run.InnerText == "Bottom line");
                Assert.NotNull(bold.RunProperties?.Bold);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineSeparatesAFloatingTextBoxFromARemovedTable() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_textbox_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "AAA";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "BBB";
                table.Rows[0].Cells[0].VerticalMerge = WordCellMerge.Restart;
                table.Rows[1].Cells[0].VerticalMerge = WordCellMerge.Continue;
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_textbox_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddTextBox("Datum plane", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_textbox_table_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // Word stops responding when a removed table follows the paragraph of a floating shape straight away, so an empty
            // paragraph goes between them, its mark both inserted and removed so accepting or rejecting every change takes it
            // away again.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Body body = redline.MainDocumentPart!.Document.Body!;
                Table table = Assert.Single(body.Elements<Table>());
                Assert.Contains(table.Elements<TableRow>(), row => row.TableRowProperties?.GetFirstChild<Deleted>() != null);
                OpenXmlElement? previous = table.PreviousSibling();
                Paragraph separator = Assert.IsType<Paragraph>(previous);
                Assert.Empty(separator.Elements<Run>());
                Assert.NotNull(separator.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Inserted>());
                Assert.NotNull(separator.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Deleted>());
                Assert.True(separator.PreviousSibling() is Paragraph shape && shape.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().Any(),
                    "The text box's paragraph should come before the separator.");
            }

            // Neither outcome keeps the separator: no empty paragraph is left before the table.
            foreach (bool accept in new[] { true, false }) {
                string resolvedPath = Path.Combine(_directoryWithFiles, accept ? "compare_redline_textbox_table_accepted.docx" : "compare_redline_textbox_table_rejected.docx");
                using (WordDocument resolved = WordDocument.Load(outputPath)) {
                    if (accept) resolved.AcceptRevisions(); else resolved.RejectRevisions();
                    resolved.Save(resolvedPath);
                }
                using var package = WordprocessingDocument.Open(resolvedPath, false);
                Assert.DoesNotContain(package.MainDocumentPart!.Document.Body!.Elements<Paragraph>(),
                    paragraph => !paragraph.Elements<Run>().Any() && paragraph.NextSibling() is Table);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineShowsTextThatReplacesAParagraphBesideANewPictureAsANewParagraph() {
            string logo = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_new_picture_paragraph_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Lorem ipsum dolor sit amet");
                document.AddParagraph("tail");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_new_picture_paragraph_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("My test with some shapes.").AddImage(logo, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.AddParagraph("tail");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_new_picture_paragraph_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The two paragraphs share no words and only the new one has a picture, so the new paragraph comes in whole with
            // its picture and the old one goes, as in Word's compare, rather than one paragraph rewritten around the picture.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                List<Paragraph> paragraphs = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ToList();
                Paragraph added = Assert.Single(paragraphs, paragraph => paragraph.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                Assert.Equal("My test with some shapes.", string.Concat(added.Descendants<Text>().Select(text => text.Text)));
                Assert.Empty(added.Descendants<DeletedText>());
                Paragraph removed = Assert.Single(paragraphs, paragraph => paragraph.Descendants<DeletedText>().Any());
                Assert.Equal("Lorem ipsum dolor sit amet", string.Concat(removed.Descendants<DeletedText>().Select(text => text.Text)));
                Assert.NotNull(removed.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Deleted>());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlinePutsATableThatEndedTheOriginalAfterTheNewContent() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_ending_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "R1C1";
                table.Rows[0].Cells[1].Paragraphs[0].Text = "R1C2";
                document.AddParagraph();
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_ending_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Some text");
                document.AddParagraph("A picture follows");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_ending_table_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The original's empty last paragraph didn't become the new text: the new paragraphs come first and the removed
            // table follows them, as in Word's compare.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                List<OpenXmlElement> blocks = redline.MainDocumentPart!.Document.Body!.ChildElements.Where(child => child is Paragraph or Table).ToList();
                int table = blocks.FindIndex(block => block is Table);
                Assert.True(table >= 0, "The removed table should be kept.");
                Assert.All(blocks.Where(block => block is Paragraph && (block.InnerText.Length > 0 || block.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any())),
                    paragraph => Assert.True(blocks.IndexOf(paragraph) < table));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineRemovesAnInsertedTableRowOnReject() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_row_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Kept";
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_row_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable table = document.AddTable(2, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Kept";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "New";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_row_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            // Rejecting removes the added row rather than leaving it empty.
            string rejectedPath = Path.Combine(_directoryWithFiles, "compare_redline_inserted_row_rejected.docx");
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                rejected.Save(rejectedPath);
            }
            using (var restored = WordprocessingDocument.Open(rejectedPath, false)) {
                TableRow row = Assert.Single(restored.MainDocumentPart!.Document.Body!.Descendants<TableRow>());
                Assert.Equal("Kept", row.InnerText);
            }
        }

        private static string ReadRedlineTestPart(string path, string partName) {
            using var archive = System.IO.Compression.ZipFile.OpenRead(path);
            using var reader = new StreamReader(archive.GetEntry(partName)!.Open());
            return reader.ReadToEnd();
        }

        private static void RewriteRedlineTestPart(string path, string partName, Func<string, string> rewrite) {
            using var archive = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Update);
            System.IO.Compression.ZipArchiveEntry entry = archive.GetEntry(partName)!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(partName).Open());
            writer.Write(rewrite(xml));
        }

        [Fact]
        public void CompareStructureRedlineComparesDocumentsAsIfTheirTrackedChangesWereAccepted() {
            var date = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_accepted_inputs_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Intro");
                document.AddParagraph("Budget ").AddInsertedText("approved", "Alice Reviewer", date);
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_accepted_inputs_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Intro");
                document.AddParagraph("Budget approved");
                document.AddParagraph("Closing ").AddDeletedText("note", "Bob Reviewer", date);
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_accepted_inputs_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "Redline Bot" });

            // Every revision is the comparison's own, and it takes the accepted source to the accepted target.
            using (var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                Body body = redline.MainDocumentPart!.Document.Body!;
                Assert.All(body.Descendants<InsertedRun>(), run => Assert.Equal("Redline Bot", run.Author?.Value));
                Assert.All(body.Descendants<DeletedRun>(), run => Assert.Equal("Redline Bot", run.Author?.Value));
            }

            Assert.Equal(new[] { "Intro", "Budget approved", "Closing " }, ResolvedParagraphs(outputPath, accept: true));
            Assert.Equal(new[] { "Intro", "Budget approved" }, ResolvedParagraphs(outputPath, accept: false));
            AssertValidRedline(outputPath);

            string[] ResolvedParagraphs(string path, bool accept) {
                using WordDocument document = WordDocument.Load(path);
                if (accept) document.AcceptRevisions(); else document.RejectRevisions();
                return document.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length > 0).ToArray();
            }
        }

        [Fact]
        public void CompareStructureRedlinePutsAPictureRemovedFromTheLastParagraphIntoTheEditedLastParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_last_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_last_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Title");
                document.AddParagraph("Closing words");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_last_picture_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // As in Word's compare, the last paragraphs of the two documents are one paragraph: the removed picture goes in
            // the edited document's last paragraph, not beside its title. The paragraphs share no words, so the new text
            // replaces the picture and comes first.
            using (var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                List<Paragraph> paragraphs = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ToList();
                Paragraph holder = Assert.Single(paragraphs, paragraph => paragraph.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                Assert.Same(paragraphs[paragraphs.Count - 1], holder);
                DeletedRun removed = Assert.Single(holder.Elements<DeletedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                Assert.Contains(holder.ChildElements.TakeWhile(child => child != removed), child => child is InsertedRun && child.Descendants<Text>().Any());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsAPictureThatLedTheReplacedLastParagraphBeforeItsRemovedText() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_leading_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = document.AddParagraph();
                paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                paragraph.AddText("One two three");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_leading_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Alpha beta gamma");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_leading_picture_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The new text replaces the whole paragraph and comes first; the removed picture keeps its place before the
            // removed text, so rejecting every change gives the original order back.
            using (var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                Paragraph holder = Assert.Single(redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>());
                List<OpenXmlElement> content = holder.ChildElements.Where(child => child is InsertedRun or DeletedRun).ToList();
                int inserted = content.FindIndex(child => child is InsertedRun && child.InnerText == "Alpha beta gamma");
                int picture = content.FindIndex(child => child is DeletedRun && child.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                int removedText = content.FindIndex(child => child is DeletedRun && child.Descendants<DeletedText>().Any(text => text.Text.Contains("One")));
                Assert.True(inserted >= 0 && picture > inserted && removedText > picture,
                    $"Expected the new text, the picture, then the removed text; got {inserted}, {picture}, {removedText}.");
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsAPictureThatLedTheReplacedLastParagraphBeforeARemovedHyperlink() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_leading_picture_link_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = document.AddParagraph();
                paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                paragraph.AddHyperlink("Open portal", new Uri("https://example.com/portal"));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_leading_picture_link_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Alpha beta gamma");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_leading_picture_link_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The removed link text sits in its hyperlink; the removed picture still goes before it, as in the original.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Paragraph holder = Assert.Single(redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>());
                List<OpenXmlElement> content = holder.ChildElements.Where(child => child is not ParagraphProperties).ToList();
                int picture = content.FindIndex(child => child.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                int link = content.FindIndex(child => child.Descendants<DeletedText>().Any(text => text.Text.Contains("Open portal")));
                Assert.True(picture >= 0 && link > picture, $"Expected the picture before the removed link; got {picture}, {link}.");
            }

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData("tab")]
        [InlineData("page")]
        public void CompareStructureRedlineKeepsARemovedLeadingPictureBeforeSeparatedText(string separator) {
            static WordParagraph Separate(WordParagraph paragraph, string separator) =>
                separator == "tab" ? paragraph.AddTab() : paragraph.AddBreak(WordBreakType.Page);

            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_{separator}_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = document.AddParagraph();
                paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                Separate(paragraph.AddText("One"), separator).AddText("two");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_{separator}_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                Separate(document.AddParagraph("One"), separator).AddText("two");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_{separator}_picture_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // Only the picture went, so the paragraph isn't replaced: the separator keeps "One" and "two" apart, and the removed
            // picture stays before the text it led.
            using (var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                Paragraph holder = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First(paragraph => paragraph.InnerText.Contains("One"));
                List<OpenXmlElement> content = holder.ChildElements.Where(child => child is Run or InsertedRun or DeletedRun).ToList();
                int picture = content.FindIndex(child => child is DeletedRun && child.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                int text = content.FindIndex(child => child.Descendants<Text>().Any(value => value.Text.Contains("One")));
                Assert.True(picture >= 0 && text > picture, $"Expected the removed picture before the text; got {picture}, {text}.");
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsStylesOfDeletedParagraphsTheTargetDoesNotDefine() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_source_styles_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Opening");
                document.AddParagraph("Removed callout");
                document.AddParagraph("Closing");
                document.Save();
            }
            // The removed paragraph uses a style of its own document, built on another one the target lacks too.
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(sourcePath, true)) {
                Styles styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                styles.Append(new Style(new StyleName { Val = "Callout base" }, new StyleRunProperties(new Bold())) { Type = StyleValues.Paragraph, StyleId = "CalloutBase" });
                styles.Append(new Style(new StyleName { Val = "Callout" }, new BasedOn { Val = "CalloutBase" },
                    new StyleParagraphProperties(new SpacingBetweenLines { Before = "480" })) { Type = StyleValues.Paragraph, StyleId = "Callout" });
                Paragraph removed = package.MainDocumentPart.Document.Body!.Elements<Paragraph>().ElementAt(1);
                removed.PrependChild(new ParagraphProperties(new ParagraphStyleId { Val = "Callout" }));
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_source_styles_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Opening");
                document.AddParagraph("Closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_source_styles_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // As in Word's compare, the deleted paragraph keeps its style, so the redline defines it and the style it is
            // based on.
            using (var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                Paragraph removed = Assert.Single(redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>(),
                    paragraph => paragraph.Descendants<DeletedText>().Any(text => text.Text == "Removed callout"));
                Assert.Equal("Callout", removed.ParagraphProperties?.ParagraphStyleId?.Val?.Value);
                List<Style> styles = redline.MainDocumentPart.StyleDefinitionsPart!.Styles!.Elements<Style>().ToList();
                Style callout = Assert.Single(styles, style => style.StyleId?.Value == "Callout");
                Assert.Equal("CalloutBase", callout.BasedOn?.Val?.Value);
                Assert.Single(styles, style => style.StyleId?.Value == "CalloutBase");
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineShowsUnrelatedParagraphsAsNewContentBeforeTheRemovedText() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_unrelated_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Shared opening");
                document.AddParagraph("Quarterly revenue grew");
                document.AddParagraph("Margins held steady");
                document.AddParagraph("Shared closing");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_unrelated_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Shared opening");
                document.AddParagraph("Hiring plans paused");
                document.AddParagraph("Office relocation scheduled");
                document.AddParagraph("Shared closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_unrelated_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // Paragraphs that share no words aren't one edited paragraph: the new ones come first, whole, and the removed
            // ones follow them, in their own order, before the next paragraph both documents keep.
            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                List<Paragraph> body = WordPartXml.Body(redline).Elements<Paragraph>().ToList();
                Assert.Equal(new[] { "Shared opening", "Hiring plans paused", "Office relocation scheduled", "Quarterly revenue grew", "Margins held steady", "Shared closing" },
                    body.Select(paragraph => paragraph.InnerText).ToArray());
                Assert.All(body.Skip(1).Take(2), paragraph => Assert.Empty(paragraph.Descendants<DeletedRun>()));
                Assert.All(body.Skip(3).Take(2), paragraph => Assert.Empty(paragraph.Descendants<InsertedRun>()));

                var errors = redline.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(new[] { "Shared opening", "Hiring plans paused", "Office relocation scheduled", "Shared closing" }, accepted.Paragraphs.Select(paragraph => paragraph.Text).ToArray());
            }
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(new[] { "Shared opening", "Quarterly revenue grew", "Margins held steady", "Shared closing" }, rejected.Paragraphs.Select(paragraph => paragraph.Text).ToArray());
            }
        }

        [Theory]
        // The removed paragraph has its own style, which rejecting the pair gives back,
        [InlineData("styled")]
        // its own paragraph mark formatting,
        [InlineData("boldMark")]
        // or stands before a table both documents keep, where rejecting puts it back.
        [InlineData("beforeTable")]
        public void CompareStructureRedlineGivesBackTheRemovedParagraphOfAPairedPlace(string form) {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_paired_place_" + form + "_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Shared opening");
                WordParagraph red = document.AddParagraph("red");
                if (form == "styled") red.Style = WordParagraphStyle.Heading1;
                if (form == "beforeTable") document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Kept cell";
                document.AddParagraph("blue green gold");
                document.AddParagraph("Shared closing");
                document.Save();
            }

            if (form == "boldMark") {
                using var package = WordprocessingDocument.Open(sourcePath, true);
                Paragraph red = package.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Single(paragraph => paragraph.InnerText == "red");
                (red.ParagraphProperties ??= new ParagraphProperties()).ParagraphMarkRunProperties = new ParagraphMarkRunProperties(new Bold());
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_paired_place_" + form + "_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Shared opening");
                if (form == "beforeTable") document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Kept cell";
                document.AddParagraph("yellow");
                document.AddParagraph("red blue green gold updated");
                document.AddParagraph("Shared closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_paired_place_" + form + "_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                List<OpenXmlElement> blocks = WordPartXml.Body(rejected).ChildElements.Where(element => element is Paragraph or Table).ToList();
                Assert.Equal(form == "beforeTable"
                        ? new[] { "Shared opening", "red", "Kept cell", "blue green gold", "Shared closing" }
                        : new[] { "Shared opening", "red", "blue green gold", "Shared closing" },
                    blocks.Select(block => block.InnerText).ToArray());
                if (form == "styled") {
                    Paragraph red = blocks.OfType<Paragraph>().Single(paragraph => paragraph.InnerText == "red");
                    Assert.Equal("Heading1", red.ParagraphProperties?.ParagraphStyleId?.Val?.Value);
                }
                if (form == "boldMark") {
                    Paragraph red = blocks.OfType<Paragraph>().Single(paragraph => paragraph.InnerText == "red");
                    Assert.NotNull(red.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Bold>());
                }
            }
        }

        [Theory]
        // A changed place pairs its paragraphs only when they're plain text in one story: a removed paragraph that ends a
        // section, is a list item (directly or through its style) or holds a picture, or one in a place a kept table crosses, stays a removed paragraph of
        // its own.
        [InlineData("sectionEnd", "red")]
        [InlineData("numbered", "red")]
        [InlineData("styleNumbered", "red")]
        [InlineData("picture", "cat")]
        [InlineData("acrossTable", "cat")]
        [InlineData("acrossWrappedTable", "cat")]
        public void CompareStructureRedlineKeepsApartTheRemovedParagraphsOfAPlaceThatIsNotPlainText(string form, string removed) {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_plain_place_" + form + "_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Shared opening");
                {
                    if (form == "numbered") document.AddList(WordListStyle.Bulleted).AddItem(removed);
                    else if (form == "picture") document.AddParagraph(removed).AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                    else document.AddParagraph(removed);
                    if (form is "acrossTable" or "acrossWrappedTable") document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Kept cell";
                    document.AddParagraph("blue green gold");
                    document.AddParagraph("Shared closing");
                    if (form == "styleNumbered") document.AddList(WordListStyle.Bulleted).AddItem("Shared item");
                }
                document.Save();
            }
            if (form == "styleNumbered") {
                // The removed paragraph takes its list from its style.
                using var package = WordprocessingDocument.Open(sourcePath, true);
                Body body = package.MainDocumentPart!.Document!.Body!;
                NumberingId numbering = (NumberingId)body.Elements<Paragraph>().Single(paragraph => paragraph.InnerText == "Shared item").ParagraphProperties!.NumberingProperties!.NumberingId!.CloneNode(true);
                package.MainDocumentPart.StyleDefinitionsPart!.Styles!.Append(new Style(new StyleName { Val = "Numbered item" },
                    new StyleParagraphProperties(new NumberingProperties(new NumberingLevelReference { Val = 0 }, numbering))) { Type = StyleValues.Paragraph, StyleId = "NumberedItem" });
                Paragraph red = body.Elements<Paragraph>().Single(paragraph => paragraph.InnerText == removed);
                (red.ParagraphProperties ??= new ParagraphProperties()).ParagraphStyleId = new ParagraphStyleId { Val = "NumberedItem" };
            }
            if (form == "acrossWrappedTable") WrapTableInContentControl(sourcePath);
            if (form == "sectionEnd") {
                using var package = WordprocessingDocument.Open(sourcePath, true);
                Paragraph red = package.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Single(paragraph => paragraph.InnerText == removed);
                (red.ParagraphProperties ??= new ParagraphProperties()).Append(new SectionProperties(new PageSize { Width = 15840U, Height = 12240U, Orient = PageOrientationValues.Landscape }));
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_plain_place_" + form + "_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Shared opening");
                {
                    if (form is "acrossTable" or "acrossWrappedTable") document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Kept cell";
                    document.AddParagraph(form is "picture" or "acrossTable" or "acrossWrappedTable" ? "cats" : "yellow");
                    document.AddParagraph(form is "picture" or "acrossTable" or "acrossWrappedTable" ? "blue green gold updated" : "red blue green gold updated");
                    document.AddParagraph("Shared closing");
                    if (form == "styleNumbered") document.AddList(WordListStyle.Bulleted).AddItem("Shared item");
                }
                document.Save();
            }

            if (form == "acrossWrappedTable") WrapTableInContentControl(targetPath);

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_plain_place_" + form + "_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            using var redline = WordprocessingDocument.Open(outputPath, false);
            Assert.Contains(redline.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>(), paragraph =>
                string.Concat(paragraph.Descendants<DeletedText>().Select(text => text.Text)) == removed && !paragraph.Descendants<InsertedRun>().Any());
        }

        private static void WrapTableInContentControl(string path) {
            using var package = WordprocessingDocument.Open(path, true);
            Table table = package.MainDocumentPart!.Document!.Body!.Elements<Table>().Single();
            var control = new SdtBlock(new SdtProperties(new SdtId { Val = 7 }), new SdtContentBlock());
            table.InsertBeforeSelf(control);
            table.Remove();
            control.SdtContentBlock!.Append(table);
        }

        [Fact]
        public void CompareStructureRedlinePairsTheParagraphsOfAChangedPlaceThatKeepsItsParagraphCount() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_paired_place_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Shared opening");
                document.AddParagraph("This document demonstrates strikethrough formatting");
                document.AddParagraph("This text has strikethrough");
                document.AddParagraph("Shared closing");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_paired_place_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Shared opening");
                document.AddParagraph("This document demonstrates subscript formatting");
                document.AddParagraph("Chemical notation uses subscript numbers");
                document.AddParagraph("Shared closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_paired_place_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The two changed paragraphs share many words taken together, so each stays one edited paragraph, its words
            // marked, even the second, whose own words are all new.
            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                List<Paragraph> body = WordPartXml.Body(redline).Elements<Paragraph>().ToList();
                Assert.Equal(4, body.Count);
                Assert.All(body.Skip(1).Take(2), paragraph => {
                    Assert.NotEmpty(paragraph.Descendants<InsertedRun>());
                    Assert.NotEmpty(paragraph.Descendants<DeletedRun>());
                    Assert.Null(paragraph.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Inserted>());
                    Assert.Null(paragraph.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Deleted>());
                });
                var errors = redline.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(new[] { "Shared opening", "This document demonstrates subscript formatting", "Chemical notation uses subscript numbers", "Shared closing" },
                    WordPartXml.Body(accepted).Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
            }
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(new[] { "Shared opening", "This document demonstrates strikethrough formatting", "This text has strikethrough", "Shared closing" },
                    WordPartXml.Body(rejected).Elements<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
            }
        }

        [Theory]
        [InlineData("tracked")]
        [InlineData("untracked")]
        [InlineData("notCompared")]
        public void CompareStructureRedlineKeepsUnrelatedParagraphsApartWhenBothStoriesEndWithAnEmptyParagraph(string formatting) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_unrelated_trailing_empty_source_{formatting}.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Quarterly revenue grew");
                document.AddParagraph().FirstLineIndent = OfficeIMO.OfficeLength.Points(12);
                document.PageSetup.Footer!.AddParagraph("Footer");
                document.Save();
            }
            using (var package = WordprocessingDocument.Open(sourcePath, true)) {
                Paragraph last = package.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Last();
                last.ParagraphProperties!.ParagraphMarkRunProperties = new ParagraphMarkRunProperties(new Bold());
            }

            // The comparison pairs the source's empty paragraph with the blank line between the new paragraphs: the
            // header the target adds shifts its alignment, and the indent gives the pair a finding of its own.
            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_unrelated_trailing_empty_target_{formatting}.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Hiring plans paused");
                document.AddParagraph();
                document.AddParagraph("Office relocation scheduled");
                document.AddParagraph();
                document.AddParagraph();
                document.PageSetup.Header!.AddParagraph("Header");
                document.PageSetup.Footer!.AddParagraph("Footer");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_unrelated_trailing_empty_output_{formatting}.docx");
            bool compared = formatting != "notCompared";
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions {
                RevisionAuthor = "OfficeIMO Tests",
                TrackFormattingFindings = formatting != "untracked",
                CompareEffectiveFormatting = compared,
                CompareParagraphStyleIds = compared,
            });

            // The two empty paragraphs that end the stories stand for each other instead, so the removed paragraph has a
            // place before the last one and isn't merged into a new paragraph word by word.
            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                List<Paragraph> body = WordPartXml.Body(redline).Elements<Paragraph>().ToList();
                Paragraph removed = Assert.Single(body, paragraph => paragraph.InnerText == "Quarterly revenue grew");
                Assert.Empty(removed.Descendants<InsertedRun>());
                Assert.Same(body[body.Count - 1], removed.NextSibling<Paragraph>());
                Assert.Equal(string.Empty, body[body.Count - 1].InnerText);
                Assert.All(body.Where(paragraph => paragraph.InnerText.Length > 0 && paragraph != removed), paragraph => Assert.Empty(paragraph.Descendants<DeletedRun>()));

                var errors = redline.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(new[] { "Hiring plans paused", "", "Office relocation scheduled", "", "" }, accepted.Paragraphs.Select(paragraph => paragraph.Text).ToArray());
                Assert.Null(accepted.Paragraphs[accepted.Paragraphs.Count - 1].FirstLineIndent);
            }
            string rejectedPath = Path.Combine(_directoryWithFiles, $"compare_redline_unrelated_trailing_empty_rejected_{formatting}.docx");
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(new[] { "Quarterly revenue grew", "" }, rejected.Paragraphs.Select(paragraph => paragraph.Text).ToArray());
                // The indent and the bold mark come back only when formatting is compared and its changes tracked.
                Assert.Equal(formatting == "tracked" ? 12 : null, rejected.Paragraphs[1].FirstLineIndent?.ToPoints());
                rejected.Save(rejectedPath);
            }
            using (var package = WordprocessingDocument.Open(rejectedPath, false)) {
                Paragraph last = package.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Last();
                Assert.Equal(formatting == "tracked", last.ParagraphProperties?.ParagraphMarkRunProperties?.GetFirstChild<Bold>() != null);
            }
        }

        [Fact]
        public void CompareStructureRedlineKeepsASectionBreakOnTheOriginalsLastEmptyParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_trailing_section_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Quarterly revenue grew");
                document.AddParagraph().FirstLineIndent = OfficeIMO.OfficeLength.Points(12);
                document.PageSetup.Footer!.AddParagraph("Footer");
                document.Save();
            }
            using (var package = WordprocessingDocument.Open(sourcePath, true)) {
                Body body = package.MainDocumentPart!.Document!.Body!;
                Paragraph last = body.Elements<Paragraph>().Last();
                last.ParagraphProperties ??= new ParagraphProperties();
                last.ParagraphProperties.Append(new SectionProperties(new PageSize { Width = 16838U, Height = 11906U, Orient = PageOrientationValues.Landscape }));
            }

            // As in the story-end case above, the comparison pairs the source's empty paragraph with a blank line of the
            // replaced content, which the redline doesn't keep.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_trailing_section_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Hiring plans paused");
                document.AddParagraph();
                document.AddParagraph("Office relocation scheduled");
                document.AddParagraph();
                document.AddParagraph();
                document.PageSetup.Header!.AddParagraph("Header");
                document.PageSetup.Footer!.AddParagraph("Footer");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_trailing_section_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var errors = redline.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
            // The removed paragraph keeps its section break, so rejecting the changes brings back the landscape section.
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                Assert.Equal(2, rejected.Sections.Count);
            }
        }

        [Fact]
        public void CompareStructureRedlineGivesRemovedParagraphsTheEditedDocumentsStyleOfTheSameName() {
            // The original names its heading style "heading 1" under a localized id, with its own outline numbering.
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_localized_style_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Introduction");
                document.AddParagraph("Scope");
                document.AddParagraph("Body text");
                document.Save();
            }
            using (var package = WordprocessingDocument.Open(sourcePath, true)) {
                Styles styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                styles.Append(new Style(new StyleName { Val = "heading 1" }, new StyleParagraphProperties(new Justification { Val = JustificationValues.Center })) {
                    Type = StyleValues.Paragraph, StyleId = "Ttulo1"
                });
                styles.Append(new Style(new StyleName { Val = "Scope Heading" }, new BasedOn { Val = "Ttulo1" }) {
                    Type = StyleValues.Paragraph, StyleId = "ScopeHeading", CustomStyle = true
                });
                styles.Save();
                // Level 2 of its outline list names the heading style.
                NumberingDefinitionsPart numberingPart = package.MainDocumentPart.NumberingDefinitionsPart ?? package.MainDocumentPart.AddNewPart<NumberingDefinitionsPart>();
                numberingPart.Numbering = new Numbering(
                    new AbstractNum(Enumerable.Range(0, 3).Select(level => new Level(
                        new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = NumberFormatValues.Decimal }, new LevelText { Val = "%" + (level + 1) + "." }) {
                        LevelIndex = level
                    }).ToArray()) { AbstractNumberId = 70 },
                    new NumberingInstance(new AbstractNumId { Val = 70 }) { NumberID = 7 });
                numberingPart.Numbering.Elements<AbstractNum>().Single().Elements<Level>().Single(level => level.LevelIndex! == 2)
                    .InsertAfter(new ParagraphStyleIdInLevel { Val = "Ttulo1" }, numberingPart.Numbering.Elements<AbstractNum>().Single().Elements<Level>().Single(level => level.LevelIndex! == 2).GetFirstChild<NumberingFormat>());
                numberingPart.Numbering.Save();
                List<Paragraph> paragraphs = package.MainDocumentPart.Document!.Body!.Elements<Paragraph>().ToList();
                paragraphs[0].ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "Ttulo1" }, new NumberingProperties(new NumberingId { Val = 7 }));
                paragraphs[1].ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "ScopeHeading" });
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_localized_style_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body text");
                document.Save();
            }
            string targetHeadingId;
            using (var package = WordprocessingDocument.Open(targetPath, true)) {
                Styles styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                Style? heading = styles.Elements<Style>().FirstOrDefault(style => string.Equals(style.StyleName?.Val?.Value, "heading 1", StringComparison.OrdinalIgnoreCase));
                if (heading == null) {
                    heading = new Style(new StyleName { Val = "heading 1" }) { Type = StyleValues.Paragraph, StyleId = "Heading1" };
                    styles.Append(heading);
                    styles.Save();
                }
                targetHeadingId = heading.StyleId!.Value!;
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_localized_style_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (var package = WordprocessingDocument.Open(outputPath, false)) {
                List<Paragraph> paragraphs = package.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
                Assert.Equal(targetHeadingId, paragraphs.Single(paragraph => paragraph.InnerText == "Introduction").ParagraphProperties?.ParagraphStyleId?.Val?.Value);
                Assert.Equal("ScopeHeading", paragraphs.Single(paragraph => paragraph.InnerText == "Scope").ParagraphProperties?.ParagraphStyleId?.Val?.Value);
                List<Style> styles = package.MainDocumentPart.StyleDefinitionsPart!.Styles!.Elements<Style>().ToList();
                Assert.DoesNotContain(styles, style => style.StyleId?.Value == "Ttulo1");
                Assert.Equal(targetHeadingId, styles.Single(style => style.StyleId?.Value == "ScopeHeading").BasedOn?.Val?.Value);
            }
            // The removed heading keeps the list level its style gave it, on itself. The carried list no longer links that
            // level to a style, so the edited document's own headings don't join it.
            using (var package = WordprocessingDocument.Open(outputPath, false)) {
                Paragraph introduction = package.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Single(paragraph => paragraph.InnerText == "Introduction");
                Assert.Equal(0, introduction.ParagraphProperties!.NumberingProperties!.NumberingLevelReference?.Val?.Value ?? 0);
                Assert.DoesNotContain(package.MainDocumentPart.NumberingDefinitionsPart!.Numbering!.Descendants<ParagraphStyleIdInLevel>(),
                    link => link.Val?.Value == targetHeadingId);
            }
        }

        [Theory]
        // The localized "heading 1" numbers its paragraphs at level 2 itself,
        [InlineData("direct")]
        // names level 0, which counts although level 2 of the list names the style,
        [InlineData("linkedLevel")]
        // inherits the number from a style it is based on,
        [InlineData("inherited")]
        // or is the base of the removed paragraph's own style, which the edited document lacks.
        [InlineData("carriedBase")]
        // The removed paragraph, or its carried style, names list 7 itself and takes level 2 from the localized heading.
        [InlineData("ownList")]
        [InlineData("carriedBaseOwnList")]
        // The carried style's base names level 0 while level 2 of the list names the base.
        [InlineData("carriedBaseLinkedLevel")]
        // The carried style names list 7 at level 0 itself, as its base does.
        [InlineData("carriedBaseOwnLevelLinkedLevel")]
        public void CompareStructureRedlineKeepsTheListNumberARemovedParagraphHadFromALocalizedStyle(string form) {
            // The edited document's "heading 1" isn't numbered.
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_localized_style_list_" + form + "_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Introduction");
                document.AddParagraph("Body text");
                document.Save();
            }
            using (var package = WordprocessingDocument.Open(sourcePath, true)) {
                NumberingDefinitionsPart numberingPart = package.MainDocumentPart!.NumberingDefinitionsPart ?? package.MainDocumentPart.AddNewPart<NumberingDefinitionsPart>();
                numberingPart.Numbering = new Numbering(
                    new AbstractNum(Enumerable.Range(0, 3).Select(level => new Level(
                        new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = NumberFormatValues.Decimal }, new LevelText { Val = "%" + (level + 1) + "." }) {
                        LevelIndex = level
                    }).ToArray()) { AbstractNumberId = 70 },
                    new NumberingInstance(new AbstractNumId { Val = 70 }) { NumberID = 7 });
                if (form.EndsWith("inkedLevel", StringComparison.Ordinal)) {
                    Level linked = numberingPart.Numbering.Elements<AbstractNum>().Single().Elements<Level>().Single(level => level.LevelIndex! == 2);
                    linked.InsertAfter(new ParagraphStyleIdInLevel { Val = "Ttulo1" }, linked.GetFirstChild<NumberingFormat>());
                }
                numberingPart.Numbering.Save();
                StyleParagraphProperties Numbered(int level) => new(new NumberingProperties(new NumberingLevelReference { Val = level }, new NumberingId { Val = 7 }));
                Styles styles = package.MainDocumentPart.StyleDefinitionsPart!.Styles!;
                var heading = new Style(new StyleName { Val = "heading 1" }) { Type = StyleValues.Paragraph, StyleId = "Ttulo1" };
                if (form == "inherited") {
                    heading.Append(new BasedOn { Val = "OutlineBase" });
                    styles.Append(new Style(new StyleName { Val = "Outline Base" }, Numbered(2)) { Type = StyleValues.Paragraph, StyleId = "OutlineBase" });
                } else {
                    heading.Append(Numbered(form.EndsWith("inkedLevel", StringComparison.Ordinal) ? 0 : 2));
                }
                styles.Append(heading);
                var scope = new Style(new StyleName { Val = "Scope Heading" }, new BasedOn { Val = "Ttulo1" }) { Type = StyleValues.Paragraph, StyleId = "ScopeHeading" };
                if (form == "carriedBaseOwnList") scope.Append(new StyleParagraphProperties(new NumberingProperties(new NumberingId { Val = 7 })));
                if (form == "carriedBaseOwnLevelLinkedLevel") scope.Append(Numbered(0));
                styles.Append(scope);
                styles.Save();
                var properties = new ParagraphProperties(new ParagraphStyleId { Val = form.StartsWith("carriedBase", StringComparison.Ordinal) ? "ScopeHeading" : "Ttulo1" });
                if (form == "ownList") properties.Append(new NumberingProperties(new NumberingId { Val = 7 }));
                package.MainDocumentPart.Document!.Body!.Elements<Paragraph>().First().ParagraphProperties = properties;
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_localized_style_list_" + form + "_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body text");
                document.Save();
            }
            string targetHeadingId;
            using (var package = WordprocessingDocument.Open(targetPath, true)) {
                Styles styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                Style? heading = styles.Elements<Style>().FirstOrDefault(style => string.Equals(style.StyleName?.Val?.Value, "heading 1", StringComparison.OrdinalIgnoreCase));
                if (heading == null) {
                    styles.Append(heading = new Style(new StyleName { Val = "heading 1" }) { Type = StyleValues.Paragraph, StyleId = "Heading1" });
                    styles.Save();
                }
                Assert.Null(heading.StyleParagraphProperties?.NumberingProperties);
                targetHeadingId = heading.StyleId!.Value!;
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_localized_style_list_" + form + "_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            // The removed paragraph keeps list 7 at its level: on itself when its own style is redirected, on its carried
            // style when that style's base is. The edited document's heading style stays unnumbered.
            using var redline = WordprocessingDocument.Open(outputPath, false);
            Paragraph introduction = redline.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Single(paragraph => paragraph.InnerText == "Introduction");
            List<Style> redlineStyles = redline.MainDocumentPart.StyleDefinitionsPart!.Styles!.Elements<Style>().ToList();
            NumberingProperties? numbering;
            if (form.StartsWith("carriedBase", StringComparison.Ordinal)) {
                Assert.Equal("ScopeHeading", introduction.ParagraphProperties!.ParagraphStyleId!.Val!.Value);
                Style scope = redlineStyles.Single(style => style.StyleId?.Value == "ScopeHeading");
                Assert.Equal(targetHeadingId, scope.BasedOn!.Val!.Value);
                numbering = scope.StyleParagraphProperties?.NumberingProperties;
            } else {
                Assert.Equal(targetHeadingId, introduction.ParagraphProperties!.ParagraphStyleId!.Val!.Value);
                numbering = introduction.ParagraphProperties.NumberingProperties;
            }
            Assert.NotNull(numbering);
            Assert.Equal(form.EndsWith("inkedLevel", StringComparison.Ordinal) ? 0 : 2, numbering!.NumberingLevelReference!.Val!.Value);
            int numId = numbering.NumberingId!.Val!.Value;
            Assert.Contains(redline.MainDocumentPart.NumberingDefinitionsPart!.Numbering!.Elements<NumberingInstance>(), instance => instance.NumberID!.Value == numId);
            Assert.Null(redlineStyles.Single(style => style.StyleId?.Value == targetHeadingId).StyleParagraphProperties?.NumberingProperties);
            // Every level the carried lists link to a style names one the redline defines, and none links the edited
            // document's heading, whose own paragraphs would otherwise join the list.
            var definedStyles = new HashSet<string>(redlineStyles.Select(style => style.StyleId!.Value!));
            Assert.All(redline.MainDocumentPart.NumberingDefinitionsPart.Numbering.Descendants<ParagraphStyleIdInLevel>(), link => {
                Assert.Contains(link.Val!.Value!, definedStyles);
                Assert.NotEqual(targetHeadingId, link.Val!.Value);
            });
        }

        [Fact]
        public void CompareStructureRedlineKeepsTheChartOfARemovedChartParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_removed_chart_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept before");
                document.AddChart(OfficeIMO.OfficeChartType.Pie,
                    new OfficeIMO.OfficeChartData(new[] { "Passed", "Failed" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 42, 30 }) }),
                    new WordChartOptions { Title = "Outcome", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });
                document.AddParagraph("Kept after");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_chart_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph("Kept after");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_chart_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // A paragraph that holds only a chart is a removed paragraph like any other: its chart stays, as removed.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                DocumentFormat.OpenXml.Wordprocessing.Drawing drawing = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.Contains("/chart", drawing.Descendants<DocumentFormat.OpenXml.Drawing.GraphicData>().Single().Uri!.Value);
                Assert.NotNull(drawing.Ancestors<DeletedRun>().FirstOrDefault());
                Assert.Single(redline.MainDocumentPart.ChartParts);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsOneCopyOfAPictureWhoseParagraphLosesItsChart() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_picture_chart_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.AddChart(OfficeIMO.OfficeChartType.Pie,
                    new OfficeIMO.OfficeChartData(new[] { "Passed" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 42 }) }),
                    new WordChartOptions { Title = "Outcome", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });
                document.AddParagraph("Kept after");
                document.Save();
            }
            // The chart's run joins the picture's paragraph.
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                int chartRun = xml.LastIndexOf("<w:r>", xml.IndexOf("/chart\"", StringComparison.Ordinal), StringComparison.Ordinal);
                int chartParagraph = xml.LastIndexOf("<w:p>", chartRun, StringComparison.Ordinal);
                int chartRunEnd = xml.IndexOf("</w:r>", chartRun, StringComparison.Ordinal) + "</w:r>".Length;
                int chartParagraphEnd = xml.IndexOf("</w:p>", chartRunEnd, StringComparison.Ordinal) + "</w:p>".Length;
                string run = xml.Substring(chartRun, chartRunEnd - chartRun);
                xml = xml.Substring(0, chartParagraph) + xml.Substring(chartParagraphEnd);
                int pictureParagraphEnd = xml.IndexOf("</w:p>", xml.IndexOf("<w:drawing", StringComparison.Ordinal), StringComparison.Ordinal);
                return xml.Substring(0, pictureParagraphEnd) + run + xml.Substring(pictureParagraphEnd);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_chart_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.AddParagraph("Kept after");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_chart_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            // Rejecting the changes gives back the original paragraph's one picture, not a second copy beside it.
            string rejectedPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_chart_rejected.docx");
            using (WordDocument rejected = WordDocument.Load(outputPath)) {
                rejected.RejectRevisions();
                rejected.Save(rejectedPath);
            }
            using var package = WordprocessingDocument.Open(rejectedPath, false);
            Assert.Single(package.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
        }

        [Fact]
        public void CompareStructureRedlineKeepsARemovedPictureRemovedInACellWhoseTextChanges() {
            // A removed picture before an unchanged plain text control, whose nearest paragraph that can hold a picture is
            // in the table cell after it, and that cell's text changes.
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_picture_changed_cell_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.AddParagraph("Fixed");
                document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "old";
                document.Save();
            }
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_changed_cell_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph("Fixed");
                document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "new";
                document.Save();
            }
            foreach (string path in new[] { sourcePath, targetPath }) {
                RewriteRedlineTestPart(path, "word/document.xml", xml => {
                    int text = xml.IndexOf("Fixed</w:t>", StringComparison.Ordinal);
                    int start = xml.LastIndexOf("<w:p>", text, StringComparison.Ordinal);
                    int end = xml.IndexOf("</w:p>", text, StringComparison.Ordinal) + "</w:p>".Length;
                    return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Fixed\"/><w:text/></w:sdtPr><w:sdtContent>" +
                        xml.Substring(start, end - start) + "</w:sdtContent></w:sdt>" + xml.Substring(end);
                });
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_changed_cell_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });
            AssertValidRedline(outputPath);

            // Wherever the picture went, it is shown as removed: accepting the changes takes it away.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                DocumentFormat.OpenXml.Wordprocessing.Drawing picture = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.NotNull(picture.Ancestors<DeletedRun>().FirstOrDefault());
            }
            string acceptedPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_changed_cell_accepted.docx");
            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                accepted.Save(acceptedPath);
            }
            using var package = WordprocessingDocument.Open(acceptedPath, false);
            Assert.Empty(package.MainDocumentPart!.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        }

        [Fact]
        public void CompareStructureRedlineKeepsTheOneParagraphOfARemovedPlainTextControl() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_removed_text_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph("Choice");
                document.AddParagraph("Kept after");
                document.Save();
            }
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                int text = xml.IndexOf("Choice</w:t>", StringComparison.Ordinal);
                int start = xml.LastIndexOf("<w:p>", text, StringComparison.Ordinal);
                int end = xml.IndexOf("</w:p>", text, StringComparison.Ordinal) + "</w:p>".Length;
                return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Choice\"/><w:text/></w:sdtPr><w:sdtContent>" +
                    xml.Substring(start, end - start) + "</w:sdtContent></w:sdt>" + xml.Substring(end);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_text_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph("Kept after");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_text_control_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // A plain text control holds one paragraph: rejecting the removal gives it back as it was.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                SdtBlock control = Assert.Single(redline.MainDocumentPart!.Document.Body!.Descendants<SdtBlock>());
                Assert.Single(control.SdtContentBlock!.Elements<Paragraph>());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlineKeepsTheNamespaceAnAlternativeOfARemovedParagraphRequires() {
            // The original binds wp14 to a pre-release namespace, so its alternative content must fall back.
            const string PreRelease = "http://schemas.microsoft.com/office/word/2008/9/16/wordprocessingDrawing";
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_required_prefix_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph("Removed");
                document.AddParagraph("Kept after");
                document.Save();
            }
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => xml
                .Replace("xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\"", "xmlns:wp14=\"" + PreRelease + "\"")
                .Replace("Removed</w:t></w:r>", "Removed</w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires=\"wp14\"><w:t>Choice</w:t></mc:Choice><mc:Fallback><w:t>Fallback</w:t></mc:Fallback></mc:AlternateContent></w:r>"));
            Assert.Contains(PreRelease, ReadRedlineTestPart(sourcePath, "word/document.xml"));
            Assert.Contains("mc:Choice", ReadRedlineTestPart(sourcePath, "word/document.xml"));

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_required_prefix_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept before");
                document.AddParagraph("Kept after");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_required_prefix_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The redline's own wp14 is the released namespace; the copied alternative still requires the original's.
            var xml = new System.Xml.XmlDocument();
            xml.LoadXml(ReadRedlineTestPart(outputPath, "word/document.xml"));
            var namespaces = new System.Xml.XmlNamespaceManager(xml.NameTable);
            namespaces.AddNamespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            System.Xml.XmlNode choice = xml.SelectSingleNode("//mc:Choice", namespaces)!;
            Assert.NotNull(choice);
            Assert.Equal(PreRelease, choice.GetNamespaceOfPrefix("wp14"));
            Assert.Equal("http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing", xml.DocumentElement!.GetNamespaceOfPrefix("wp14"));

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData("<w:comboBox><w:listItem w:displayText=\"Two\" w:value=\"Two\"/></w:comboBox>", true)]
        [InlineData("<w:text/>", true)]
        [InlineData("<w:comboBox><w:listItem w:displayText=\"Two\" w:value=\"Two\"/></w:comboBox>", false)]
        [InlineData("<w:text/>", false)]
        public void CompareStructureRedlineKeepsARemovedPictureOutOfATextOnlyContentControl(string kind, bool inTable) {
            // A removed picture right after a removed text-only control, on its own or in the table cell of a removed block
            // control.
            string control = "<w:sdt><w:sdtPr><w:alias w:val=\"Choice\"/>" + kind + "</w:sdtPr><w:sdtContent><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:sdtContent></w:sdt>";
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_text_control_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept before");
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Placeholder";
                document.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }
            RewriteRedlineTestPart(sourcePath, "word/document.xml", xml => {
                int cell = xml.IndexOf("<w:p>", xml.IndexOf("<w:tc>", StringComparison.Ordinal), StringComparison.Ordinal);
                int cellEnd = xml.IndexOf("</w:p>", cell, StringComparison.Ordinal) + "</w:p>".Length;
                xml = xml.Substring(0, cell) + control + xml.Substring(cellEnd);
                if (!inTable) {
                    int table = xml.IndexOf("<w:tbl>", StringComparison.Ordinal);
                    return xml.Substring(0, table) + control + xml.Substring(xml.IndexOf("</w:tbl>", StringComparison.Ordinal) + "</w:tbl>".Length);
                }
                int start = xml.IndexOf("<w:tbl>", StringComparison.Ordinal);
                int end = xml.IndexOf("</w:tbl>", StringComparison.Ordinal) + "</w:tbl>".Length;
                return xml.Substring(0, start) + "<w:sdt><w:sdtPr><w:alias w:val=\"Terms\"/></w:sdtPr><w:sdtContent>" +
                    xml.Substring(start, end - start) + "</w:sdtContent></w:sdt>" + xml.Substring(end);
            });

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_text_control_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept before");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_text_control_picture_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // Word won't open a document with a picture in a combo box or plain text control.
            using (var redline = WordprocessingDocument.Open(outputPath, false)) {
                Body body = redline.MainDocumentPart!.Document.Body!;
                DocumentFormat.OpenXml.Wordprocessing.Drawing picture = Assert.Single(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.NotNull(picture.Ancestors<DeletedRun>().FirstOrDefault());
                Assert.DoesNotContain(picture.Ancestors<SdtBlock>(), sdt => sdt.SdtProperties!.Elements().Any(property => property.LocalName is "comboBox" or "text"));
                Assert.Equal(inTable ? 1 : 0, body.Descendants<Table>().Count());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareStructureRedlinePutsRemovedParagraphsBeforeAContentControlThatEndsTheStory() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_trailing_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Quarterly revenue grew");
                document.AddParagraph();
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_trailing_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Hiring plans paused");
                document.AddParagraph();
                document.Save();
            }
            using (var package = WordprocessingDocument.Open(targetPath, true)) {
                Body body = package.MainDocumentPart!.Document!.Body!;
                Paragraph last = body.Elements<Paragraph>().Last();
                var control = new SdtBlock(new SdtProperties(new SdtId { Val = 7 }), new SdtContentBlock());
                body.InsertBefore(control, last);
                last.Remove();
                control.SdtContentBlock!.Append(last);
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_trailing_control_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (var package = WordprocessingDocument.Open(outputPath, false)) {
                Paragraph removed = Assert.Single(package.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>(), paragraph => paragraph.InnerText == "Quarterly revenue grew");
                Assert.IsType<Body>(removed.Parent);
                Assert.IsType<SdtBlock>(removed.NextSibling());
            }
        }

        [Fact]
        public void CompareStructureRedlineKeepsRemovedParagraphsInsideAContentControlAfterWrappedContent() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_control_wrapped_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                foreach (string text in new[] { "Alpha", "Removed", "Omega", "End" }) document.AddParagraph(text);
                document.Save();
            }

            // The control opens with custom XML holding Alpha, so Omega isn't its first content.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_control_wrapped_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                foreach (string text in new[] { "Alpha", "Omega", "End" }) document.AddParagraph(text);
                document.Save();
            }
            using (var package = WordprocessingDocument.Open(targetPath, true)) {
                Body body = package.MainDocumentPart!.Document!.Body!;
                List<Paragraph> paragraphs = body.Elements<Paragraph>().ToList();
                var control = new SdtBlock(new SdtProperties(new SdtId { Val = 7 }), new SdtContentBlock());
                body.InsertBefore(control, paragraphs[0]);
                paragraphs[0].Remove();
                paragraphs[1].Remove();
                control.SdtContentBlock!.Append(new CustomXmlBlock(paragraphs[0]) { Element = "item" }, paragraphs[1]);
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_control_wrapped_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath,
                new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests", CompareContentControls = false });

            using (var package = WordprocessingDocument.Open(outputPath, false)) {
                Assert.Equal(new[] { "Alpha", "Removed", "Omega", "End" },
                    package.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().Select(paragraph => paragraph.InnerText).ToArray());
            }
        }

        [Fact]
        public void CompareStructureRedlineKeepsNumbersOfDeletedListItemsTheTargetHasNoListFor() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_list_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Steps");
                WordList list = document.AddList(WordListStyle.Numbered);
                list.AddItem("Open the valve");
                list.AddItem("Close the valve");
                document.AddParagraph("Done");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_list_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Steps");
                document.AddParagraph("Done");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_list_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                // Like Word, the deleted items keep their numbers: the list they use is copied into the redline.
                List<Paragraph> items = WordPartXml.Body(redline).Elements<Paragraph>()
                    .Where(paragraph => paragraph.ParagraphProperties?.NumberingProperties != null).ToList();
                Assert.Equal(new[] { "Open the valve", "Close the valve" }, items.Select(item => string.Concat(item.Descendants<DeletedText>().Select(text => text.Text))));
                Numbering numbering = Assert.IsType<Numbering>(WordPartXml.Numbering(redline));
                foreach (Paragraph item in items) {
                    int numId = item.ParagraphProperties!.NumberingProperties!.NumberingId!.Val!.Value;
                    NumberingInstance instance = Assert.Single(numbering.Elements<NumberingInstance>(), num => num.NumberID?.Value == numId);
                    Assert.Single(numbering.Elements<AbstractNum>(), definition => definition.AbstractNumberId?.Value == instance.AbstractNumId?.Val?.Value);
                }

                var errors = redline.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            // Rejecting the deletions gives the numbered list back.
            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            Assert.Equal(new[] { "Open the valve", "Close the valve" }, rejected.Paragraphs.Where(paragraph => paragraph.IsListItem).Select(paragraph => paragraph.Text));
        }

        [Fact]
        public void CompareStructureRedlineKeepsPictureOfDeletedParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Overview");
                WordParagraph figure = document.AddParagraph("Logo: ");
                figure.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.AddParagraph("Closing");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Overview");
                document.AddParagraph("Closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_picture_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                // Like Word, the deleted paragraph keeps its picture as deleted content, once, with its text.
                Body body = WordPartXml.Body(redline);
                DocumentFormat.OpenXml.Wordprocessing.Drawing drawing = Assert.Single(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Paragraph deleted = Assert.IsType<Paragraph>(drawing.Ancestors<Paragraph>().First());
                Assert.NotNull(drawing.Ancestors<DeletedRun>().FirstOrDefault());
                Assert.Equal("Logo: ", string.Concat(deleted.Descendants<DeletedText>().Select(text => text.Text)));

                var errors = redline.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            // The picture's image is part of the redline.
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false)) {
                string embed = Assert.Single(package.MainDocumentPart!.Document!.Body!.Descendants<A.Blip>()).Embed!.Value!;
                Assert.IsAssignableFrom<DocumentFormat.OpenXml.Packaging.ImagePart>(package.MainDocumentPart.GetPartById(embed));
            }

            // Rejecting the deletion gives the paragraph back with its picture.
            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            Assert.Contains(rejected.Paragraphs, paragraph => paragraph.Text.StartsWith("Logo:", StringComparison.Ordinal));
            Assert.Single(WordPartXml.Body(rejected).Descendants<A.Blip>());

            // A caller that doesn't compare images gets no picture in the deleted paragraph.
            string withoutImages = Path.Combine(_directoryWithFiles, "compare_redline_deleted_picture_no_images.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, withoutImages, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests", CompareImages = false });
            using WordDocument filtered = WordDocument.Load(withoutImages, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Assert.Empty(WordPartXml.Body(filtered).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        }

        [Fact]
        public void CompareStructureRedlineKeepsDeletedFieldInsideItsSection() {
            // A table of contents whose field ends in the empty paragraph that ends its section, and more text after it.
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_toc_section_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Introduction");
                document.AddParagraph("Contents");
                document.AddParagraph("Entry one");
                document.AddSection();
                document.AddParagraph("Chapter one");
                document.AddParagraph("Chapter two");
                document.AddParagraph("Closing");
                document.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(sourcePath, true)) {
                List<Paragraph> paragraphs = package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ToList();
                paragraphs[1].InsertAt(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }), paragraphs[1].ParagraphProperties == null ? 0 : 1);
                paragraphs[1].InsertAfter(new Run(new FieldCode(" TOC \\o \"1-3\" ") { Space = SpaceProcessingModeValues.Preserve }), paragraphs[1].Elements<Run>().First());
                paragraphs[1].InsertAfter(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }), paragraphs[1].Elements<Run>().ElementAt(1));
                Assert.NotNull(paragraphs[3].ParagraphProperties?.SectionProperties);
                paragraphs[3].AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_toc_section_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Introduction");
                document.AddParagraph("Closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_toc_section_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The deleted paragraphs keep the source order, so the field ends where it did, before the chapters. A field
            // left open over the rest of the document takes all of it as its result, and Word can stop responding on it.
            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            List<Paragraph> body = WordPartXml.Body(redline).Elements<Paragraph>().ToList();
            int fieldEnd = body.FindIndex(paragraph => paragraph.Descendants<FieldChar>().Any(field => field.FieldCharType?.Value == FieldCharValues.End));
            int chapter = body.FindIndex(paragraph => paragraph.InnerText.Contains("Chapter one", StringComparison.Ordinal));
            Assert.True(fieldEnd >= 0 && chapter >= 0 && fieldEnd < chapter, $"field end at {fieldEnd}, chapter at {chapter}");
            Assert.NotNull(body[fieldEnd].ParagraphProperties?.SectionProperties);

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureRedlineKeepsEmbeddedObjectsOnTheirOwnShapes() {
            const string Vml = "xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\"";
            static string Picture(string shapeId, string? objectId) =>
                $"<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:object {Vml}><v:shape id=\"{shapeId}\" style=\"width:20pt;height:20pt\" />" +
                (objectId == null ? string.Empty : $"<o:OLEObject Type=\"Embed\" ProgID=\"Package\" ShapeID=\"{objectId}\" DrawAspect=\"Icon\" ObjectID=\"_1\" />") + "</w:object></w:r>";

            // The edited paragraph keeps its objects as deleted content. The second shape's id is the one the first is renamed
            // to, so a rename done shape by shape moves both objects onto it.
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_ole_shapes_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept");
                document.AddParagraph("Objects of the first draft");
                document.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(sourcePath, true)) {
                Paragraph edited = package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ElementAt(1);
                edited.AppendChild(new Run(Picture("sourceShape", "sourceShape")));
                edited.AppendChild(new Run(Picture("OfficeIMOImageRedline2", "OfficeIMOImageRedline2")));
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_ole_shapes_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept");
                document.Save();
            }
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(targetPath, true)) {
                package.MainDocumentPart!.Document.Body!.Elements<Paragraph>().First().AppendChild(new Run(Picture("targetShape", null)));
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_ole_shapes_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using var redline = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputPath, false);
            Paragraph copy = redline.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single(paragraph => paragraph.InnerText.Contains("draft", StringComparison.Ordinal));
            List<EmbeddedObject> objects = copy.Descendants<EmbeddedObject>().ToList();
            Assert.Equal(2, objects.Count);
            foreach (EmbeddedObject embedded in objects) {
                string shapeId = embedded.Descendants<DocumentFormat.OpenXml.Vml.Shape>().Single().Id!.Value!;
                string objectShapeId = embedded.Descendants<DocumentFormat.OpenXml.Vml.Office.OleObject>().Single().ShapeId!.Value!;
                Assert.Equal(shapeId, objectShapeId);
            }
        }

        [Fact]
        public void CompareStructureRedlineKeepsSectionBreakBeforeDeletedLastParagraph() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_last_paragraph_section_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Heading");
                document.AddSection();
                document.AddParagraph("Tail");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_last_paragraph_section_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Heading");
                document.AddSection();
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_last_paragraph_section_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            // The removed last paragraph can't take its own mark; the mark before it ends a section both documents keep,
            // so accepting gives the target's two sections.
            using WordDocument accepted = WordDocument.Load(outputPath);
            accepted.AcceptRevisions();
            Assert.Equal(2, accepted.Sections.Count);
            Assert.DoesNotContain(accepted.Paragraphs, paragraph => paragraph.Text.Contains("Tail", StringComparison.Ordinal));
        }

        [Fact]
        public void CompareRedlineKeepsUnchangedWordsAndRunStylesInACell() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_cell_word_replacement");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            WriteCell(source, "annual");
            WriteCell(target, "monthly");

            WordDocumentComparer.Compare(source, target, output);

            using (var result = WordprocessingDocument.Open(output, false)) {
                var cell = result.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Last();
                var inserted = Assert.Single(cell.Descendants<InsertedRun>());
                var deleted = Assert.Single(cell.Descendants<DeletedRun>());
                Assert.Equal("monthly", inserted.InnerText);
                Assert.Equal("annual", deleted.InnerText);
                Assert.Single(inserted.Descendants<Italic>());
                Assert.Single(deleted.Descendants<Italic>());
                var label = cell.Elements<Paragraph>().Single().Elements<Run>().First();
                Assert.Equal("Billing ", label.InnerText);
                Assert.NotNull(label.RunProperties?.Bold);
            }
            foreach (bool accept in new[] { true, false }) {
                using var package = WordprocessingDocument.Open(ResolveRedline(output, prefix, accept), false);
                var cell = package.MainDocumentPart!.Document.Body!.Descendants<TableCell>().Last();
                Assert.Equal(accept ? "Billing monthly plan" : "Billing annual plan", cell.InnerText);
            }

            static void WriteCell(string path, string interval) {
                using WordDocument document = WordDocument.Create(path);
                var cells = document.AddTable(1, 2).Rows[0].Cells;
                cells[0].Paragraphs[0].Text = "Account";
                var paragraph = cells[1].Paragraphs[0];
                paragraph.AddText("Billing ").Bold = true;
                paragraph.AddText(interval).Italic = true;
                paragraph.AddText(" plan");
                document.Save();
            }
        }

        [Fact]
        public void CompareStructureRedlineKeepsCellCommentsWithTheirRows() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_cell_comments_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordTable products = document.AddTable(2, 2);
                products.Rows[0].Cells[0].Paragraphs[0].Text = "Product A";
                products.Rows[0].Cells[1].Paragraphs[0].Text = "100";
                products.Rows[0].Cells[1].Paragraphs[0].AddComment("Price of A.", "Alice Reviewer", "AR");
                products.Rows[1].Cells[0].Paragraphs[0].Text = "Product B";
                products.Rows[1].Cells[1].Paragraphs[0].Text = "100";
                document.AddParagraph("Between");
                WordTable amounts = document.AddTable(1, 1);
                amounts.Rows[0].Cells[0].Paragraphs[0].Text = "Anchor";
                amounts.Rows[0].Cells[0].Paragraphs[0].AddComment("Anchor note.", "Alice Reviewer", "AR");
                amounts.Rows[0].Cells[0].AddParagraph("Amount 100");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_cell_comments_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordTable products = document.AddTable(1, 2);
                products.Rows[0].Cells[0].Paragraphs[0].Text = "Product B";
                products.Rows[0].Cells[1].Paragraphs[0].Text = "100";
                document.AddParagraph("Between");
                WordTable amounts = document.AddTable(1, 1);
                amounts.Rows[0].Cells[0].Paragraphs[0].Text = "Added before the anchor";
                amounts.Rows[0].Cells[0].AddParagraph("Anchor");
                amounts.Rows[0].Cells[0].AddParagraph("Amount 101");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_cell_comments_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            List<WordComment> comments = WordComment.GetAllComments(redline).ToList();
            // The removed row's comment isn't put on the row that is left.
            TableRow productB = body.Descendants<TableRow>().First(row => row.InnerText.Contains("Product B", StringComparison.Ordinal));
            Assert.DoesNotContain(productB.Descendants<CommentReference>(), reference =>
                comments.Any(comment => comment.Text == "Price of A." && comment.Id == reference.Id?.Value));
            // A comment in a cell whose text changed stays with that cell, though a paragraph was added before it.
            WordComment anchor = Assert.Single(comments, comment => comment.Text == "Anchor note.");
            TableCell anchorCell = body.Descendants<TableCell>().First(cell => cell.InnerText.Contains("Anchor", StringComparison.Ordinal));
            Assert.Contains(anchorCell.Descendants<CommentReference>(), reference => reference.Id?.Value == anchor.Id);

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureRedlineKeepsBookmarksOfDeletedParagraphs() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_bookmark_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept paragraph").AddBookmark("Shared");
                document.AddParagraph("Removed heading").AddBookmark("RemovedTarget");
                document.AddParagraph("Closing paragraph");
                document.Save();
            }
            // The removed bookmark runs on into the paragraph both documents keep.
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(sourcePath, true)) {
                Body sourceBody = package.MainDocumentPart!.Document.Body!;
                string id = sourceBody.Descendants<BookmarkStart>().Single(start => start.Name?.Value == "RemovedTarget").Id!.Value!;
                sourceBody.Descendants<BookmarkEnd>().Single(end => end.Id?.Value == id).Remove();
                sourceBody.Elements<Paragraph>().Last().AppendChild(new BookmarkEnd { Id = id });
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_bookmark_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept paragraph").AddBookmark("Shared");
                document.AddParagraph("Closing paragraph");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_bookmark_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            // A field or link that points at the deleted text still finds it; the target's own bookmark isn't repeated.
            BookmarkStart removed = Assert.Single(body.Descendants<BookmarkStart>(), start => start.Name?.Value == "RemovedTarget");
            Paragraph deleted = removed.Ancestors<Paragraph>().Single();
            Assert.Contains(deleted.Descendants<DeletedText>(), text => text.Text.Contains("Removed heading", StringComparison.Ordinal));
            BookmarkEnd removedEnd = Assert.Single(body.Descendants<BookmarkEnd>(), end => end.Id?.Value == removed.Id?.Value);
            Assert.Equal("Closing paragraph", removedEnd.Ancestors<Paragraph>().Single().InnerText);
            Assert.Single(body.Descendants<BookmarkStart>(), start => start.Name?.Value == "Shared");
            Assert.Equal(body.Descendants<BookmarkStart>().Count(), body.Descendants<BookmarkStart>().Select(start => start.Id?.Value).Distinct().Count());

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureRedlineKeepsDeletedTableWhereItStood() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_table_place_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Introduction");
                document.AddParagraph("Figures follow");
                WordTable table = document.AddTable(2, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Quarter";
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Q1";
                document.AddParagraph("Closing remarks");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_table_place_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Introduction");
                document.AddParagraph("Closing remarks");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_table_place_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            // The deleted table stays between the deleted paragraph before it and the paragraph after it, not at the end.
            List<string> blocks = WordPartXml.Body(redline).ChildElements
                .Select(element => element switch {
                    Table => "table",
                    Paragraph paragraph => paragraph.InnerText,
                    _ => null
                })
                .Where(block => !string.IsNullOrEmpty(block))
                .Select(block => block!)
                .ToList();
            Assert.Equal(new[] { "Introduction", "Figures follow", "table", "Closing remarks" }, blocks);

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareRedlineKeepsCommentAfterLastRenderedPageBreak() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_comment_on_page_boundary");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            using (WordDocument original = WordDocument.Create(source))
            using (WordDocument edited = WordDocument.Create(target)) {
                original.AddParagraph("Appendix").AddComment("Verify references.", "Alice", "A");
                edited.AddParagraph("Appendix");
                original.Save();
                edited.Save();
            }
            using (var package = WordprocessingDocument.Open(source, true)) {
                var reference = package.MainDocumentPart!.Document.Body!.Descendants<CommentReference>().Single();
                reference.InsertBeforeSelf(new LastRenderedPageBreak());
            }

            WordDocumentComparer.Compare(source, target, output);

            using var result = WordprocessingDocument.Open(output, false);
            var main = result.MainDocumentPart!;
            var paragraph = Assert.Single(main.Document.Body!.Elements<Paragraph>());
            Assert.Equal("Appendix", paragraph.InnerText);
            var comment = Assert.Single(main.WordprocessingCommentsPart!.Comments!.Elements<Comment>());
            Assert.Equal("Verify references.", comment.InnerText);
            Assert.Equal(comment.Id!.Value, Assert.Single(paragraph.Descendants<CommentReference>()).Id!.Value);
            Assert.Equal(comment.Id.Value, Assert.Single(paragraph.Descendants<CommentRangeStart>()).Id!.Value);
            Assert.Equal(comment.Id.Value, Assert.Single(paragraph.Descendants<CommentRangeEnd>()).Id!.Value);
        }

        [Fact]
        public void CompareStructureRedlineKeepsSourceCommentsTheTargetDropped() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_source_comments_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept text").AddComment("Check the figures.", "Alice Reviewer", "AR");
                document.AddParagraph("Removed text").AddComment("Why remove this?", "Alice Reviewer", "AR");
                document.AddParagraph("Shared note").AddComment("Kept by both.", "Bob Reviewer", "BR");
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell text";
                table.Rows[0].Cells[0].Paragraphs[0].AddComment("Cell note.", "Alice Reviewer", "AR");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_source_comments_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept text");
                document.AddParagraph("Shared note").AddComment("Kept by both.", "Bob Reviewer", "BR");
                document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Cell text";
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_source_comments_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            // Like Word's compare, the redline keeps the comments of both documents, each once.
            List<WordComment> comments = WordComment.GetAllComments(redline).ToList();
            Assert.Equal(new[] { "Cell note.", "Check the figures.", "Kept by both.", "Why remove this?" }, comments.Select(comment => comment.Text).OrderBy(text => text, StringComparer.Ordinal));

            Body body = WordPartXml.Body(redline);
            Assert.Equal(4, body.Descendants<CommentReference>().Select(reference => reference.Id?.Value).Distinct().Count());
            Assert.Single(Assert.Single(body.Descendants<TableCell>()).Descendants<CommentReference>());
            Paragraph kept = body.Elements<Paragraph>().First(paragraph => paragraph.InnerText.StartsWith("Kept text", StringComparison.Ordinal));
            Assert.Single(kept.Descendants<CommentReference>());
            Paragraph removed = body.Elements<Paragraph>().First(paragraph => paragraph.Descendants<DeletedText>().Any(text => text.Text.Contains("Removed text", StringComparison.Ordinal)));
            Assert.Single(removed.Descendants<CommentReference>());
            Assert.Single(removed.Descendants<CommentRangeStart>());
            Assert.Single(removed.Descendants<CommentRangeEnd>());

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }
    }
}
