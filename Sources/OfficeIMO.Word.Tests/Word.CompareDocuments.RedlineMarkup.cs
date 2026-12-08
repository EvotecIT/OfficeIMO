using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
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

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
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

        [Fact]
        public void CompareStructureRedlineShowsUnrelatedRewriteAsNewAndRemovedParagraphs() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_unrelated_rewrite_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Overview");
                document.AddParagraph("Quarterly revenue grew in every region.");
                document.AddParagraph("Closing");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_unrelated_rewrite_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Overview");
                document.AddParagraph("Staff onboarding now takes two weeks.");
                document.AddParagraph("Closing");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_unrelated_rewrite_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly })) {
                // With no words in common, Word shows the new paragraph and then the removed one, each whole.
                List<string> blocks = WordPartXml.Body(redline).Elements<Paragraph>()
                    .Select(paragraph => paragraph.Elements<InsertedRun>().Any() ? "+" + paragraph.InnerText
                        : paragraph.Elements<DeletedRun>().Any() ? "-" + string.Concat(paragraph.Descendants<DeletedText>().Select(text => text.Text))
                        : paragraph.InnerText)
                    .ToList();
                Assert.Equal(new[] { "Overview", "+Staff onboarding now takes two weeks.", "-Quarterly revenue grew in every region.", "Closing" }, blocks);
            }

            using (WordDocument accepted = WordDocument.Load(outputPath)) {
                accepted.AcceptRevisions();
                Assert.Equal(new[] { "Overview", "Staff onboarding now takes two weeks.", "Closing" }, WordPartXml.Body(accepted).Elements<Paragraph>().Select(paragraph => paragraph.InnerText));
            }

            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            Assert.Equal(new[] { "Overview", "Quarterly revenue grew in every region.", "Closing" }, WordPartXml.Body(rejected).Elements<Paragraph>().Select(paragraph => paragraph.InnerText));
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

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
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
                document.AddParagraph("Section one").ParagraphAlignment = WordParagraphAlignment.Center;
                document.AddSection();
                document.AddParagraph("Section two");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_section_ppr_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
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

            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly })) {
                // Like Word, the deleted paragraph that ended the first section keeps its section break, with the header it had.
                Paragraph deleted = Assert.Single(WordPartXml.Body(redline).Elements<Paragraph>(), paragraph => paragraph.ParagraphProperties?.SectionProperties != null);
                Assert.NotNull(deleted.ParagraphProperties!.ParagraphMarkRunProperties?.GetFirstChild<Deleted>());
                SectionProperties section = deleted.ParagraphProperties.SectionProperties!;
                Assert.Single(section.Elements<HeaderReference>());
                Assert.Contains(WordPartXml.Headers(redline), header => header.InnerText.Contains("Cover header", StringComparison.Ordinal));
                Assert.Equal(2, redline.Sections.Count);

                var errors = redline.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            // Rejecting the deletion gives the source back: the cover page in its own section, with its header.
            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            Assert.Equal(2, rejected.Sections.Count);
            Assert.Contains(rejected.Sections[0].Paragraphs, paragraph => paragraph.Text == "Cover page");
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

            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly })) {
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

            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly })) {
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

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_bookmark_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept paragraph").AddBookmark("Shared");
                document.AddParagraph("Closing paragraph");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_deleted_bookmark_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
            Body body = WordPartXml.Body(redline);
            // A field or link that points at the deleted text still finds it; the target's own bookmark isn't repeated.
            BookmarkStart removed = Assert.Single(body.Descendants<BookmarkStart>(), start => start.Name?.Value == "RemovedTarget");
            Paragraph deleted = removed.Ancestors<Paragraph>().Single();
            Assert.Contains(deleted.Descendants<DeletedText>(), text => text.Text.Contains("Removed heading", StringComparison.Ordinal));
            Assert.Single(body.Descendants<BookmarkEnd>(), end => end.Id?.Value == removed.Id?.Value);
            Assert.Single(body.Descendants<BookmarkStart>(), start => start.Name?.Value == "Shared");
            Assert.Equal(body.Descendants<BookmarkStart>().Count(), body.Descendants<BookmarkStart>().Select(start => start.Id?.Value).Distinct().Count());

            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        [Fact]
        public void CompareStructureRedlineKeepsRemovedHeaderAsDeletedContent() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_removed_header_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Header.AddParagraph("Confidential draft");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_header_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_removed_header_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using (WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly })) {
                Header header = Assert.Single(WordPartXml.Headers(redline));
                Assert.Contains(header.Descendants<DeletedRun>(), run => run.InnerText == "Confidential draft" && run.Author?.Value == "OfficeIMO Tests");
                Assert.DoesNotContain(header.Descendants<Text>(), text => text.Text.Length > 0);
                Assert.Single(WordPartXml.Body(redline).Descendants<HeaderReference>());

                var errors = redline.ValidateDocument();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }

            // Accepting the changes leaves the header empty, as in the target; rejecting them restores its text.
            using WordDocument rejected = WordDocument.Load(outputPath);
            rejected.RejectRevisions();
            Assert.Contains(WordPartXml.Headers(rejected).Single().Descendants<Text>(), text => text.Text == "Confidential draft");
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

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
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
        public void CompareStructureRedlineKeepsSourceCommentsTheTargetDropped() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_source_comments_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Kept text").AddComment("Alice Reviewer", "AR", "Check the figures.");
                document.AddParagraph("Removed text").AddComment("Alice Reviewer", "AR", "Why remove this?");
                document.AddParagraph("Shared note").AddComment("Bob Reviewer", "BR", "Kept by both.");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_source_comments_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Kept text");
                document.AddParagraph("Shared note").AddComment("Bob Reviewer", "BR", "Kept by both.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_source_comments_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions { RevisionAuthor = "OfficeIMO Tests" });

            using WordDocument redline = WordDocument.Load(outputPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
            // Like Word's compare, the redline keeps the comments of both documents, each once.
            List<WordComment> comments = WordComment.GetAllComments(redline).ToList();
            Assert.Equal(new[] { "Check the figures.", "Kept by both.", "Why remove this?" }, comments.Select(comment => comment.Text).OrderBy(text => text, StringComparer.Ordinal));

            Body body = WordPartXml.Body(redline);
            Assert.Equal(3, body.Descendants<CommentReference>().Select(reference => reference.Id?.Value).Distinct().Count());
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
