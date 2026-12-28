using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private static readonly WordComparisonOptions StoryRedlineOptions = new() {
            OutputMode = WordComparisonOutputMode.TrackedChanges,
            RevisionAuthor = "OfficeIMO Tests",
            RevisionDate = new DateTime(2026, 12, 8, 9, 0, 0, DateTimeKind.Utc)
        };

        [Fact]
        public void CompareRedlineWritesSourceHeaderAndFooterTheTargetLacksAsDeleted() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_missing_header_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Header!.AddParagraph("Classification: Internal");
                document.PageSetup.Footer!.AddParagraph("Page footer text");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_missing_header_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_missing_header_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(new[] { "Classification: Internal" }, SectionStoryText<HeaderReference>(rejected, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Page footer text" }, SectionStoryText<FooterReference>(rejected, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Body stays stable." }, BodyText(rejected));
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Empty(SectionStoryText<HeaderReference>(accepted, 0, HeaderFooterValues.Default));
                Assert.Empty(SectionStoryText<FooterReference>(accepted, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Body stays stable." }, BodyText(accepted));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsImagesInATableOfASourceHeaderTheTargetLacks() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_missing_header_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                WordTable table = document.PageSetup.Header!.AddTable(1, 2);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Logo";
                table.Rows[0].Cells[0].Paragraphs[0].Bold = true;
                table.Rows[0].Cells[1].Paragraphs[0].AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_missing_header_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_missing_header_table_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                MainDocumentPart main = rejected.MainDocumentPart!;
                HeaderReference reference = Assert.Single(main.Document!.Body!.Descendants<SectionProperties>().First().Elements<HeaderReference>());
                HeaderPart header = (HeaderPart)main.GetPartById(reference.Id!.Value!);
                DocumentFormat.OpenXml.Drawing.Blip blip = Assert.Single(header.Header!.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                Assert.IsAssignableFrom<ImagePart>(header.GetPartById(blip.Embed!.Value!));
                Run logo = Assert.Single(header.Header.Descendants<Run>(), run => run.InnerText == "Logo");
                Assert.NotNull(logo.RunProperties?.Bold);
                // The picture comes back with its header only, not as a second copy in the body.
                Assert.Empty(main.Document.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Empty(SectionHeaderPart(accepted, 0).Header!.Descendants<Table>());
            }

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CompareRedlineLeavesOutSourceHeaderAndFooterWhoseFindingsAreNotTracked(bool restrictScopes) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_untracked_header_source_{restrictScopes}.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Header!.AddParagraph("Classification: Internal");
                document.PageSetup.Footer!.AddParagraph("Page footer text");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_untracked_header_target_{restrictScopes}.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            var options = new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                RevisionAuthor = StoryRedlineOptions.RevisionAuthor,
                RevisionDate = StoryRedlineOptions.RevisionDate
            };
            if (restrictScopes) {
                options.IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Comment };
            } else {
                options.TrackTextFindings = false;
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_untracked_header_output_{restrictScopes}.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, options);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Empty(SectionStoryText<HeaderReference>(rejected, 0, HeaderFooterValues.Default));
                Assert.Empty(SectionStoryText<FooterReference>(rejected, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Body stays stable." }, BodyText(rejected));
            }
        }

        [Fact]
        public void CompareRedlineWritesSourceFootnoteTheTargetLacksAsDeleted() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_missing_footnote_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Anchor paragraph").AddFootnote("Source footnote text");
                document.AddParagraph("Second paragraph");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_missing_footnote_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Anchor paragraph");
                document.AddParagraph("Second paragraph");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_missing_footnote_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(new[] { "Anchor paragraph", "Second paragraph" }, BodyText(rejected));
                FootnoteReference reference = Assert.Single(rejected.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>());
                Footnote note = rejected.MainDocumentPart.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(item => item.Id?.Value == reference.Id?.Value);
                Assert.Equal(new[] { "Source footnote text" }, note.Elements<Paragraph>().Select(paragraph => paragraph.InnerText.Trim()).Where(text => text.Length > 0));
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Equal(new[] { "Anchor paragraph", "Second paragraph" }, BodyText(accepted));
                Assert.Empty(accepted.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsADeletedFootnoteWhoseNumberTheTargetGaveAnotherNote() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_reused_footnote_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Anchor paragraph").AddFootnote("Source note");
                document.AddParagraph("Second paragraph");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_reused_footnote_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Anchor paragraph");
                document.AddParagraph("Second paragraph").AddFootnote("Target note");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_reused_footnote_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Paragraph anchor = rejected.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().First(paragraph => paragraph.InnerText.StartsWith("Anchor", StringComparison.Ordinal));
                FootnoteReference reference = Assert.Single(anchor.Descendants<FootnoteReference>());
                Footnote note = rejected.MainDocumentPart.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(item => item.Id?.Value == reference.Id?.Value);
                Assert.Equal("Source note", note.InnerText.Trim());
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                FootnoteReference reference = Assert.Single(accepted.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>());
                Footnote note = accepted.MainDocumentPart.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(item => item.Id?.Value == reference.Id?.Value);
                Assert.Equal("Target note", note.InnerText.Trim());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineRestoresTheSourceNoteOfAReplacedFootnoteReference() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_replaced_footnote_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Anchor paragraph").AddFootnote("Note seven");
                document.Save();
            }

            // The target's note has another number and other text.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_replaced_footnote_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Anchor paragraph").AddFootnote("Note nine");
                document.Save();
            }

            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                target.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>().Single().Id = 9;
                target.MainDocumentPart.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(note => note.Id?.Value == 1).Id = 9;
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_replaced_footnote_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            foreach ((bool accept, string text) in new[] { (false, "Note seven"), (true, "Note nine") }) {
                using WordprocessingDocument resolved = OpenResolved(outputPath, accept);
                FootnoteReference reference = Assert.Single(resolved.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>());
                Footnote note = resolved.MainDocumentPart.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(item => item.Id?.Value == reference.Id?.Value);
                Assert.Equal(text, note.InnerText.Trim());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineTracksIdenticalHeadersInEverySection() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_section_headers_source.docx");
            CreateSectionHeaderDocument(sourcePath, "Classification: Draft");
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_section_headers_target.docx");
            CreateSectionHeaderDocument(targetPath, "Classification: Final");

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_section_headers_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(new[] { "Classification: Draft" }, SectionStoryText<HeaderReference>(rejected, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Classification: Draft" }, SectionStoryText<HeaderReference>(rejected, 1, HeaderFooterValues.Default));
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Equal(new[] { "Classification: Final" }, SectionStoryText<HeaderReference>(accepted, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Classification: Final" }, SectionStoryText<HeaderReference>(accepted, 1, HeaderFooterValues.Default));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineGivesASectionItsOwnHeaderWhenTheTargetSectionShowsAnEarlierOne() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_header_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Header A");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Header B");
                document.Save();
            }

            // The target's second section has no header of its own, so it shows the first section's.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_header_target.docx");
            CreateSectionHeaderDocument(targetPath, "Header A2");
            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                target.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().ElementAt(1).Elements<HeaderReference>().Single().Remove();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_header_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(new[] { "Header A" }, SectionStoryText<HeaderReference>(rejected, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Header B" }, SectionStoryText<HeaderReference>(rejected, 1, HeaderFooterValues.Default));
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Equal(new[] { "Header A2" }, SectionStoryText<HeaderReference>(accepted, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Header A2" }, SectionStoryText<HeaderReference>(accepted, 1, HeaderFooterValues.Default));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineGivesALaterSectionItsPairedHeaderBackAfterAnEarlierSectionGetsItsOwn() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_returning_header_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Header A");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Header B");
                WordSection third = document.AddSection();
                third.AddParagraph("Third section body");
                third.PageSetup.Header!.AddParagraph("Header A");
                document.Save();
            }

            // Every target section shows the first section's header.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_returning_header_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Header A2");
                document.AddSection().AddParagraph("Second section body");
                document.AddSection().AddParagraph("Third section body");
                document.Save();
            }

            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                foreach (SectionProperties section in target.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Skip(1)) {
                    foreach (HeaderReference reference in section.Elements<HeaderReference>().ToList()) reference.Remove();
                }
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_returning_header_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(new[] { "Header A" }, SectionStoryText<HeaderReference>(rejected, 0, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Header B" }, SectionStoryText<HeaderReference>(rejected, 1, HeaderFooterValues.Default));
                Assert.Equal(new[] { "Header A" }, SectionStoryText<HeaderReference>(rejected, 2, HeaderFooterValues.Default));
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                for (int section = 0; section < 3; section++) {
                    Assert.Equal(new[] { "Header A2" }, SectionStoryText<HeaderReference>(accepted, section, HeaderFooterValues.Default));
                }
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineWritesCustomXmlWrappedContentOfASourceHeaderTheTargetLacks() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_custom_xml_header_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Header!.AddParagraph("Wrapped header");
                document.Save();
            }

            using (WordprocessingDocument source = WordprocessingDocument.Open(sourcePath, true)) {
                Header header = source.MainDocumentPart!.HeaderParts.Single().Header!;
                List<Paragraph> paragraphs = header.Elements<Paragraph>().ToList();
                var wrapper = new CustomXmlBlock { Uri = "urn:officeimo:tests", Element = "classification" };
                header.InsertBefore(wrapper, paragraphs[0]);
                foreach (Paragraph paragraph in paragraphs) {
                    paragraph.Remove();
                    wrapper.Append(paragraph);
                }
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_custom_xml_header_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_custom_xml_header_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(new[] { "Wrapped header" }, SectionStoryText<HeaderReference>(rejected, 0, HeaderFooterValues.Default));
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Empty(SectionStoryText<HeaderReference>(accepted, 0, HeaderFooterValues.Default));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsTheFormattingOfAHeaderWithTheSameTextAsAnother() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_twin_formatting_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header").Bold = true;
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header").Italic = true;
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_formatting_target.docx");
            File.Copy(sourcePath, targetPath, overwrite: true);

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_formatting_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                List<SectionProperties> sections = output.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().ToList();
                HeaderPart second = (HeaderPart)output.MainDocumentPart.GetPartById(sections[1].Elements<HeaderReference>().Single().Id!.Value!);
                RunProperties properties = Assert.Single(second.Header!.Descendants<Run>().Select(run => run.RunProperties).OfType<RunProperties>());
                Assert.NotNull(properties.Italic);
                Assert.Null(properties.Bold);
            }
        }

        [Fact]
        public void CompareRedlineTracksAPictureInAHeaderAddedForAnInheritedTargetHeader() {
            string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                WordParagraph header = document.PageSetup.Header!.AddParagraph("Header A");
                header.AddImage(imagePath);
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Header B");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                WordParagraph header = document.PageSetup.Header!.AddParagraph("Header A");
                header.AddImage(imagePath);
                document.AddSection().AddParagraph("Second section body");
                document.Save();
            }

            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                foreach (SectionProperties section in target.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Skip(1)) {
                    foreach (HeaderReference reference in section.Elements<HeaderReference>().ToList()) reference.Remove();
                }
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_picture_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(new[] { "Header B" }, SectionStoryText<HeaderReference>(rejected, 1, HeaderFooterValues.Default));
                Assert.Empty(SectionHeaderPart(rejected, 1).Header!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Equal(new[] { "Header A" }, SectionStoryText<HeaderReference>(accepted, 1, HeaderFooterValues.Default));
                HeaderPart header = SectionHeaderPart(accepted, 1);
                Assert.Single(header.Header!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                DocumentFormat.OpenXml.Drawing.Blip blip = Assert.Single(header.Header.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                Assert.IsAssignableFrom<ImagePart>(header.GetPartById(blip.Embed!.Value!));
            }

            // The copy of the target's header holds its own drawing ids: the original header is still in use.
            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                List<uint> ids = output.MainDocumentPart!.HeaderParts
                    .SelectMany(part => part.Header!.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>())
                    .Select(properties => properties.Id!.Value).ToList();
                Assert.Equal(2, ids.Count);
                Assert.Equal(ids.Count, ids.Distinct().Count());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsTheFormattingOfATableInAHeaderAddedForAnInheritedTargetHeader() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_table_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                WordTable table = document.PageSetup.Header!.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Header A";
                table.Rows[0].Cells[0].Paragraphs[0].Bold = true;
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Header B");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_table_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                WordTable table = document.PageSetup.Header!.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Header A";
                table.Rows[0].Cells[0].Paragraphs[0].Bold = true;
                document.AddSection().AddParagraph("Second section body");
                document.Save();
            }

            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                foreach (SectionProperties section in target.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Skip(1)) {
                    foreach (HeaderReference reference in section.Elements<HeaderReference>().ToList()) reference.Remove();
                }
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_table_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(new[] { "Header B" }, SectionStoryText<HeaderReference>(rejected, 1, HeaderFooterValues.Default));
                Assert.Empty(SectionHeaderPart(rejected, 1).Header!.Descendants<Table>());
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Single(SectionHeaderPart(accepted, 1).Header!.Descendants<Table>());
                Run run = Assert.Single(SectionHeaderPart(accepted, 1).Header!.Descendants<Run>(), item => item.InnerText == "Header A");
                Assert.NotNull(run.RunProperties?.Bold);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsAContentControlInAHeaderAddedForAnInheritedTargetHeader() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_control_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Header A");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Header B");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_control_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Header A");
                document.AddSection().AddParagraph("Second section body");
                document.Save();
            }

            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                MainDocumentPart main = target.MainDocumentPart!;
                foreach (SectionProperties section in main.Document!.Body!.Descendants<SectionProperties>().Skip(1)) {
                    foreach (HeaderReference reference in section.Elements<HeaderReference>().ToList()) reference.Remove();
                }

                Header header = main.HeaderParts.Single().Header!;
                Paragraph paragraph = header.Elements<Paragraph>().Single(item => item.InnerText == "Header A");
                var control = new SdtBlock(new SdtProperties(new Tag { Val = "classification" }), new SdtContentBlock());
                header.InsertBefore(control, paragraph);
                paragraph.Remove();
                control.SdtContentBlock!.Append(paragraph);
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_control_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(new[] { "Header B" }, SectionStoryText<HeaderReference>(rejected, 1, HeaderFooterValues.Default));
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                SdtBlock control = Assert.Single(SectionHeaderPart(accepted, 1).Header!.Descendants<SdtBlock>());
                Assert.Equal("classification", control.SdtProperties!.GetFirstChild<Tag>()!.Val!.Value);
                Assert.Equal("Header A", control.SdtContentBlock!.InnerText);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineGivesAMatchingHeaderItsOwnSourceFormatting() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_twin_source_formatting_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header").Bold = true;
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_source_formatting_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header").Italic = true;
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header").Italic = true;
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_source_formatting_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Run run = Assert.Single(SectionHeaderPart(rejected, 1).Header!.Descendants<Run>(), item => item.InnerText == "Same header");
                Assert.NotNull(run.RunProperties?.Bold);
                Assert.Null(run.RunProperties?.Italic);
            }

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Run run = Assert.Single(SectionHeaderPart(accepted, 1).Header!.Descendants<Run>(), item => item.InnerText == "Same header");
                Assert.NotNull(run.RunProperties?.Italic);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsAPictureInCompatibilityMarkupOfASourceHeaderTheTargetLacks() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_compatibility_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Header!.AddParagraph("Logo").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.Save();
            }

            // The picture run sits in paragraph-level compatibility markup, with a text fallback.
            using (WordprocessingDocument source = WordprocessingDocument.Open(sourcePath, true)) {
                Header header = source.MainDocumentPart!.HeaderParts.Single().Header!;
                if (header.LookupNamespace("wp") == null) header.AddNamespaceDeclaration("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing");
                Run picture = header.Descendants<Run>().Single(run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                var compatibility = new AlternateContent(
                    new AlternateContentChoice(picture.CloneNode(true)) { Requires = "wp" },
                    new AlternateContentFallback(new Run(new Text("[logo]"))));
                picture.InsertBeforeSelf(compatibility);
                picture.Remove();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_compatibility_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_compatibility_picture_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                HeaderPart header = SectionHeaderPart(output, 0);
                AlternateContent compatibility = Assert.Single(header.Header!.Descendants<AlternateContent>());
                Assert.NotEmpty(compatibility.Descendants<DeletedRun>());
                DocumentFormat.OpenXml.Drawing.Blip blip = Assert.Single(compatibility.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                Assert.IsAssignableFrom<ImagePart>(header.GetPartById(blip.Embed!.Value!));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsAnEmptiedChoiceAheadOfTheChoiceWithThePicture() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_compatibility_choices_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Header!.AddParagraph("Logo").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.Save();
            }

            // Beside the shown picture, compatibility markup whose first supported choice holds only a bookmark and whose
            // second, which the source didn't show, holds another copy of the picture.
            using (WordprocessingDocument source = WordprocessingDocument.Open(sourcePath, true)) {
                Header header = source.MainDocumentPart!.HeaderParts.Single().Header!;
                if (header.LookupNamespace("wp") == null) header.AddNamespaceDeclaration("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing");
                Run picture = header.Descendants<Run>().Single(run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                picture.InsertAfterSelf(new AlternateContent(
                    new AlternateContentChoice(new BookmarkStart { Id = "7", Name = "Mark" }, new BookmarkEnd { Id = "7" }) { Requires = "wp" },
                    new AlternateContentChoice(picture.CloneNode(true)) { Requires = "wp" },
                    new AlternateContentFallback(new Run(new Text("[logo]")))));
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_compatibility_choices_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_compatibility_choices_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                AlternateContent compatibility = Assert.Single(SectionHeaderPart(output, 0).Header!.Descendants<AlternateContent>());
                AlternateContentChoice[] choices = compatibility.Elements<AlternateContentChoice>().ToArray();
                Assert.Equal(2, choices.Length);
                Assert.Empty(choices[0].Descendants<Run>());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsDeletedLinkInThePictureOnlyHeaderThatUsesIt() {
            string prefix = Path.Combine(_directoryWithFiles, "compare_picture_header_link");
            string source = prefix + "_source.docx", target = prefix + "_target.docx", output = prefix + "_output.docx";
            var address = new Uri("https://example.com/portal");
            using (WordDocument document = WordDocument.Create(source)) {
                document.AddParagraph("Body");
                document.PageSetup.Header!.AddParagraph("Portal: ").AddHyperlink("Open portal", address);
                document.Save();
            }
            using (WordDocument document = WordDocument.Create(target)) {
                document.AddParagraph("Body");
                document.PageSetup.Header!.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.Save();
            }
            using (var package = WordprocessingDocument.Open(target, true)) {
                Header header = SectionHeaderPart(package, 0).Header!;
                foreach (var blank in header.Elements<Paragraph>().Where(p => !p.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any()).ToList()) blank.Remove();
            }

            WordDocumentComparer.Compare(source, target, output, StoryRedlineOptions);

            using (var package = WordprocessingDocument.Open(output, false)) {
                HeaderPart part = SectionHeaderPart(package, 0);
                Hyperlink link = Assert.Single(part.Header!.Descendants<Hyperlink>());
                Assert.Equal(address, part.HyperlinkRelationships.Single(r => r.Id == link.Id!.Value).Uri);
                Assert.Equal("Open portal", Assert.Single(link.Descendants<DeletedRun>()).InnerText);
            }
            AssertValidRedline(output);
        }

        [Fact]
        public void CompareRedlineDoesNotReportAHyperlinkOfADeletedHeaderAsUntracked() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_header_hyperlink_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                document.PageSetup.Header!.AddParagraph("Portal: ").AddHyperlink("Open portal", new Uri("https://example.com/portal"));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_header_hyperlink_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_header_hyperlink_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                RevisionAuthor = "OfficeIMO Tests",
                RevisionDate = new DateTime(2026, 12, 8, 9, 0, 0, DateTimeKind.Utc),
                TrackFeatureFindings = true
            });

            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.Hyperlink && finding.ChangeKind == WordComparisonChangeKind.Deleted);
            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                Hyperlink link = Assert.Single(SectionHeaderPart(output, 0).Header!.Descendants<Hyperlink>());
                Assert.Equal("Open portal", string.Concat(link.Descendants<DeletedRun>().Select(run => run.InnerText)));
            }
            Assert.DoesNotContain(result.Limitations, limitation => limitation.Code == "redline-report-only-findings");
            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsADeletedPictureOfASourceSectionTheTargetLacks() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_extra_section_picture_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Logo").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_extra_section_picture_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.AddParagraph("Second section body");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_extra_section_picture_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            Assert.Contains(result.Findings, finding => finding.Scope == WordComparisonScope.Image && finding.ChangeKind == WordComparisonChangeKind.Deleted);
            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                // The last sections of both documents are one section, so its removed header shows the picture.
                int last = output.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Count() - 1;
                HeaderPart header = SectionHeaderPart(output, last);
                DeletedRun deleted = Assert.Single(header.Header!.Descendants<DeletedRun>(),
                    run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                DocumentFormat.OpenXml.Drawing.Blip blip = Assert.Single(deleted.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                Assert.IsAssignableFrom<ImagePart>(header.GetPartById(blip.Embed!.Value!));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineLeavesTheTextOfADeletedHeaderOutOfAnImageOnlyComparison() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_image_only_header_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                WordHeader header = document.PageSetup.Header!;
                header.AddParagraph("Confidential");
                header.AddParagraph("Logo").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_image_only_header_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_image_only_header_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                RevisionAuthor = "OfficeIMO Tests",
                RevisionDate = new DateTime(2026, 12, 8, 9, 0, 0, DateTimeKind.Utc),
                IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Image }
            });

            Assert.All(result.Findings, finding => Assert.Equal(WordComparisonScope.Image, finding.Scope));
            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                HeaderPart header = SectionHeaderPart(output, 0);
                Assert.Empty(header.Header!.Descendants<DeletedText>());
                Assert.DoesNotContain("Confidential", header.Header.InnerText, StringComparison.Ordinal);
                DeletedRun picture = Assert.Single(header.Header.Descendants<DeletedRun>(),
                    run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                DocumentFormat.OpenXml.Drawing.Blip blip = Assert.Single(picture.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                Assert.IsAssignableFrom<ImagePart>(header.GetPartById(blip.Embed!.Value!));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineGivesASectionNamingAnEarlierSectionsHeaderItsOwnSourceHeader() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_explicit_shared_header_source.docx");
            CreateThreeSectionHeaderDocument(sourcePath, "Alpha header", "Beta header", "Beta header");

            // The second section names the first section's header part itself, rather than inheriting it.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_explicit_shared_header_target.docx");
            CreateThreeSectionHeaderDocument(targetPath, "Xray header", "Unused header", "Beta header");
            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                MainDocumentPart main = target.MainDocumentPart!;
                List<SectionProperties> sections = main.Document!.Body!.Descendants<SectionProperties>().ToList();
                HeaderReference first = sections[0].Elements<HeaderReference>().Single();
                HeaderReference second = sections[1].Elements<HeaderReference>().Single();
                HeaderPart unused = (HeaderPart)main.GetPartById(second.Id!.Value!);
                second.Id = first.Id!.Value;
                main.DeletePart(unused);
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_explicit_shared_header_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal("Alpha header", SectionHeaderPart(rejected, 0).Header!.InnerText);
                Assert.Equal("Beta header", SectionHeaderPart(rejected, 1).Header!.InnerText);
                Assert.Equal("Beta header", SectionHeaderPart(rejected, 2).Header!.InnerText);
            }
            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Equal("Xray header", SectionHeaderPart(accepted, 0).Header!.InnerText);
                Assert.Equal("Xray header", SectionHeaderPart(accepted, 1).Header!.InnerText);
                Assert.Equal("Beta header", SectionHeaderPart(accepted, 2).Header!.InnerText);
            }

            AssertValidRedline(outputPath);
        }

        private static void CreateThreeSectionHeaderDocument(string path, string first, string second, string third) {
            using WordDocument document = WordDocument.Create(path);
            document.AddParagraph("First section body");
            document.PageSetup.Header!.AddParagraph(first);
            WordSection secondSection = document.AddSection();
            secondSection.AddParagraph("Second section body");
            secondSection.PageSetup.Header!.AddParagraph(second);
            WordSection thirdSection = document.AddSection();
            thirdSection.AddParagraph("Third section body");
            thirdSection.PageSetup.Header!.AddParagraph(third);
            document.Save();
        }

        [Fact]
        public void CompareRedlineGivesAMatchingHeaderItsOwnSourceFormattingWhenTheReadPairIsUnchanged() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_twin_unchanged_pair_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header").Bold = true;
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_unchanged_pair_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_unchanged_pair_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Null(Assert.Single(SectionHeaderPart(rejected, 0).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold);
                Assert.NotNull(Assert.Single(SectionHeaderPart(rejected, 1).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold);
            }
            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Null(Assert.Single(SectionHeaderPart(accepted, 1).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineLeavesPicturesOutOfADeletedHeaderWhenImagesAreNotCompared() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_header_images_excluded_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                WordHeader header = document.PageSetup.Header!;
                header.AddParagraph("Confidential");
                header.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_header_images_excluded_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_header_images_excluded_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                RevisionAuthor = "OfficeIMO Tests",
                RevisionDate = new DateTime(2026, 12, 8, 9, 0, 0, DateTimeKind.Utc),
                ExcludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Image }
            });

            Assert.DoesNotContain(result.Findings, finding => finding.Scope == WordComparisonScope.Image);
            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                Header header = SectionHeaderPart(output, 0).Header!;
                Assert.Contains(header.Descendants<DeletedText>(), text => text.Text == "Confidential");
                Assert.Empty(header.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
            }

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CompareRedlineLeavesAPictureUntrackedInAHeaderAddedForAnInheritedTargetHeaderWhenImagesAreNotCompared(bool withHyperlink) {
            // The picture shares a run with the text; a hyperlink keeps the word diff from splitting the paragraph.
            string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_inherited_picture_untracked_source_{withHyperlink}.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                WordParagraph headerA = document.PageSetup.Header!.AddParagraph("Header A");
                headerA.AddImage(imagePath);
                if (withHyperlink) headerA.AddHyperlink(" portal", new Uri("https://example.com/portal"));
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Header B");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_inherited_picture_untracked_target_{withHyperlink}.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                WordParagraph headerA = document.PageSetup.Header!.AddParagraph("Header A");
                headerA.AddImage(imagePath);
                if (withHyperlink) headerA.AddHyperlink(" portal", new Uri("https://example.com/portal"));
                document.AddSection().AddParagraph("Second section body");
                document.Save();
            }

            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                foreach (SectionProperties section in target.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Skip(1)) {
                    foreach (HeaderReference reference in section.Elements<HeaderReference>().ToList()) reference.Remove();
                }
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_inherited_picture_untracked_output_{withHyperlink}.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                RevisionAuthor = "OfficeIMO Tests",
                RevisionDate = new DateTime(2026, 12, 8, 9, 0, 0, DateTimeKind.Utc),
                ExcludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Image }
            });

            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                Header header = SectionHeaderPart(output, 1).Header!;
                Assert.Single(header.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.DoesNotContain(header.Descendants<InsertedRun>(), run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                Assert.Contains(header.Descendants<InsertedRun>(), run => run.InnerText.Contains("Header A", StringComparison.Ordinal));
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineKeepsBlockCompatibilityContentOfAnInheritedHeader() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_block_compatibility_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Header A");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Header B");
                document.Save();
            }

            // The second target section inherits the first section's header.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_block_compatibility_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Header A");
                document.AddSection().AddParagraph("Second section body");
                document.Save();
            }

            // In both documents the first header's paragraph sits in block-level compatibility markup.
            foreach (string path in new[] { sourcePath, targetPath }) {
                using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
                Header header = SectionHeaderPart(document, 0).Header!;
                if (header.LookupNamespace("w14") == null) header.AddNamespaceDeclaration("w14", "http://schemas.microsoft.com/office/word/2010/wordml");
                Paragraph paragraph = header.Elements<Paragraph>().Single(item => item.InnerText == "Header A");
                paragraph.InsertBeforeSelf(new AlternateContent(
                    new AlternateContentChoice(paragraph.CloneNode(true)) { Requires = "w14" },
                    new AlternateContentFallback(new Paragraph(new Run(new Text("Fallback A"))))));
                paragraph.Remove();
                if (path == targetPath) {
                    foreach (SectionProperties section in document.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Skip(1)) {
                        foreach (HeaderReference reference in section.Elements<HeaderReference>().ToList()) reference.Remove();
                    }
                }
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_block_compatibility_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                string text = SectionHeaderPart(accepted, 1).Header!.InnerText;
                Assert.Contains("Header A", text);
                Assert.DoesNotContain("Header B", text);
            }
            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                string text = SectionHeaderPart(rejected, 1).Header!.InnerText;
                Assert.Contains("Header B", text);
                Assert.DoesNotContain("Header A", text);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineGivesASectionInheritingAHeaderItsOwnSourceFormatting() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_source_formatting_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header").Bold = true;
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_source_formatting_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                document.AddSection().AddParagraph("Second section body");
                document.Save();
            }

            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                foreach (SectionProperties section in target.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Skip(1)) {
                    foreach (HeaderReference reference in section.Elements<HeaderReference>().ToList()) reference.Remove();
                }
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_inherited_source_formatting_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Null(Assert.Single(SectionHeaderPart(rejected, 0).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold);
                Assert.NotNull(Assert.Single(SectionHeaderPart(rejected, 1).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold);
            }
            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Null(Assert.Single(SectionHeaderPart(accepted, 1).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold);
            }

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineGivesAReusedTwinHeaderEachSectionsOwnSourceFormatting(bool boldSecond) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_reused_twin_source_{boldSecond}.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                WordParagraph secondHeader = second.PageSetup.Header!.AddParagraph("Same header");
                WordSection third = document.AddSection();
                third.AddParagraph("Third section body");
                WordParagraph thirdHeader = third.PageSetup.Header!.AddParagraph("Same header");
                (boldSecond ? secondHeader : thirdHeader).Bold = true;
                document.Save();
            }

            // The first two target sections show separate, identical plain headers; the third inherits the second's.
            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_reused_twin_target_{boldSecond}.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header");
                document.AddSection().AddParagraph("Third section body");
                document.Save();
            }

            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                foreach (SectionProperties section in target.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Skip(2)) {
                    foreach (HeaderReference reference in section.Elements<HeaderReference>().ToList()) reference.Remove();
                }
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_reused_twin_output_{boldSecond}.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal(boldSecond, Assert.Single(SectionHeaderPart(rejected, 1).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold != null);
                Assert.Equal(!boldSecond, Assert.Single(SectionHeaderPart(rejected, 2).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold != null);
            }
            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Null(Assert.Single(SectionHeaderPart(accepted, 2).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold);
            }

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void CompareRedlineKeepsTheParagraphStyleOfAHeaderWithTheSameTextAsAnother(bool styleFormatsRuns) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_header_paragraph_style_source_{styleFormatsRuns}.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_header_paragraph_style_target_{styleFormatsRuns}.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header");
                document.Save();
            }

            // Both documents define a paragraph style, bold or only centered; only the second source header uses it.
            foreach (string path in new[] { sourcePath, targetPath }) {
                using WordprocessingDocument document = WordprocessingDocument.Open(path, true);
                MainDocumentPart main = document.MainDocumentPart!;
                StyleDefinitionsPart styles = main.StyleDefinitionsPart ?? main.AddNewPart<StyleDefinitionsPart>();
                styles.Styles ??= new Styles();
                styles.Styles.Append(styleFormatsRuns
                    ? new Style(new StyleName { Val = "Bold Header" }, new StyleRunProperties(new Bold())) { Type = StyleValues.Paragraph, StyleId = "BoldHeader" }
                    : new Style(new StyleName { Val = "Bold Header" }, new StyleParagraphProperties(new Justification { Val = JustificationValues.Center })) { Type = StyleValues.Paragraph, StyleId = "BoldHeader" });
                if (path == sourcePath) {
                    Paragraph paragraph = SectionHeaderPart(document, 1).Header!.Elements<Paragraph>().Single(item => item.InnerText == "Same header");
                    paragraph.ParagraphProperties ??= new ParagraphProperties();
                    paragraph.ParagraphProperties.ParagraphStyleId = new ParagraphStyleId { Val = "BoldHeader" };
                }
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_header_paragraph_style_output_{styleFormatsRuns}.docx");
            // Only runs are compared: a style that formats only the paragraph isn't a difference.
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                RevisionAuthor = StoryRedlineOptions.RevisionAuthor,
                RevisionDate = StoryRedlineOptions.RevisionDate,
                IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Run }
            });

            if (!styleFormatsRuns) {
                using WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false);
                Assert.Empty(SectionHeaderPart(output, 1).Header!.Descendants<InsertedRun>());
                Assert.Empty(SectionHeaderPart(output, 1).Header!.Descendants<DeletedRun>());
                AssertValidRedline(outputPath);
                return;
            }

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Contains(SectionHeaderPart(rejected, 1).Header!.Elements<Paragraph>(),
                    item => item.InnerText == "Same header" && item.ParagraphProperties?.ParagraphStyleId?.Val?.Value == "BoldHeader");
            }
            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.DoesNotContain(SectionHeaderPart(accepted, 1).Header!.Elements<Paragraph>(),
                    item => item.ParagraphProperties?.ParagraphStyleId?.Val?.Value == "BoldHeader");
            }

            AssertValidRedline(outputPath);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CompareRedlineKeepsTheTextOfAnInheritedHeaderUntrackedWhenOnlyPicturesAreTracked(bool mixedRun) {
            string sourcePath = Path.Combine(_directoryWithFiles, $"compare_redline_inherited_picture_only_source_{mixedRun}.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                WordParagraph headerA = document.PageSetup.Header!.AddParagraph("Header A");
                if (mixedRun) headerA.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"));
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Header B").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                document.Save();
            }

            // The second target section inherits the first section's header, which has text and possibly a picture.
            string targetPath = Path.Combine(_directoryWithFiles, $"compare_redline_inherited_picture_only_target_{mixedRun}.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                WordParagraph headerA = document.PageSetup.Header!.AddParagraph("Header A");
                if (mixedRun) headerA.AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"));
                document.AddSection().AddParagraph("Second section body");
                document.Save();
            }

            if (mixedRun) {
                // Adding a picture to a paragraph with text puts both in one run.
                using WordprocessingDocument target = WordprocessingDocument.Open(targetPath, false);
                Assert.Contains(SectionHeaderPart(target, 0).Header!.Descendants<Run>(),
                    run => run.Elements<Text>().Any() && run.Elements<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
            }

            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                foreach (SectionProperties section in target.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Skip(1)) {
                    foreach (HeaderReference reference in section.Elements<HeaderReference>().ToList()) reference.Remove();
                }
            }

            string outputPath = Path.Combine(_directoryWithFiles, $"compare_redline_inherited_picture_only_output_{mixedRun}.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                RevisionAuthor = StoryRedlineOptions.RevisionAuthor,
                RevisionDate = StoryRedlineOptions.RevisionDate,
                TrackTextFindings = false
            });

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                HeaderPart header = SectionHeaderPart(rejected, 1);
                Assert.Contains("Header A", header.Header!.InnerText);
                Assert.Single(header.Header.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
            }
            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                HeaderPart header = SectionHeaderPart(accepted, 1);
                Assert.Contains("Header A", header.Header!.InnerText);
                Assert.Equal(mixedRun ? 1 : 0, header.Header.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Count());
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineReportsAHyperlinkOfAHeaderCopiedOnlyForItsPictures() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_picture_copy_hyperlink_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Body stays stable.");
                WordHeader header = document.PageSetup.Header!;
                header.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                header.AddParagraph("Portal: ").AddHyperlink("Open portal", new Uri("https://example.com/portal"));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_copy_hyperlink_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Body stays stable.");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_picture_copy_hyperlink_output.docx");
            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                RevisionAuthor = "OfficeIMO Tests",
                RevisionDate = new DateTime(2026, 12, 8, 9, 0, 0, DateTimeKind.Utc),
                TrackFeatureFindings = true,
                IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Image, WordComparisonScope.Hyperlink }
            });

            using (WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false)) {
                Assert.Empty(SectionHeaderPart(output, 0).Header!.Descendants<Hyperlink>());
            }
            Assert.Contains(result.Limitations, limitation => limitation.Code == "redline-report-only-findings");
        }

        [Fact]
        public void CompareRedlineGivesAMatchingHeaderItsOwnSourceWhenOnlyItsTargetFormattingDiffers() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_twin_target_formatting_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_target_formatting_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header").Bold = true;
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_target_formatting_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Null(Assert.Single(SectionHeaderPart(rejected, 1).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold);
            }
            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.NotNull(Assert.Single(SectionHeaderPart(accepted, 1).Header!.Descendants<Run>(), item => item.InnerText == "Same header").RunProperties?.Bold);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineGivesASectionNamingAnUnchangedSharedHeaderItsDeletedSourceHeader() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_explicit_unchanged_shared_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Alpha header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Beta header");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_explicit_unchanged_shared_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Alpha header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Unused header");
                document.Save();
            }
            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                MainDocumentPart main = target.MainDocumentPart!;
                List<SectionProperties> sections = main.Document!.Body!.Descendants<SectionProperties>().ToList();
                HeaderReference second = sections[1].Elements<HeaderReference>().Single();
                HeaderPart unused = (HeaderPart)main.GetPartById(second.Id!.Value!);
                second.Id = sections[0].Elements<HeaderReference>().Single().Id!.Value;
                main.DeletePart(unused);
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_explicit_unchanged_shared_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            using (WordprocessingDocument rejected = OpenResolved(outputPath, accept: false)) {
                Assert.Equal("Alpha header", SectionHeaderPart(rejected, 0).Header!.InnerText);
                Assert.Equal("Beta header", SectionHeaderPart(rejected, 1).Header!.InnerText);
            }
            using (WordprocessingDocument accepted = OpenResolved(outputPath, accept: true)) {
                Assert.Equal("Alpha header", SectionHeaderPart(accepted, 1).Header!.InnerText);
            }

            AssertValidRedline(outputPath);
        }

        [Fact]
        public void CompareRedlineLeavesHeaderFormattingAloneWhenRunsAreOutOfScope() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_twin_formatting_out_of_scope_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header").Bold = true;
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_formatting_out_of_scope_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("First section body");
                document.PageSetup.Header!.AddParagraph("Same header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section body");
                second.PageSetup.Header!.AddParagraph("Same header");
                document.Save();
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_twin_formatting_out_of_scope_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, new WordComparisonOptions {
                OutputMode = WordComparisonOutputMode.TrackedChanges,
                RevisionAuthor = "OfficeIMO Tests",
                RevisionDate = new DateTime(2026, 12, 8, 9, 0, 0, DateTimeKind.Utc),
                IncludedScopes = new HashSet<WordComparisonScope> { WordComparisonScope.Comment }
            });

            using WordprocessingDocument output = WordprocessingDocument.Open(outputPath, false);
            foreach (HeaderPart header in output.MainDocumentPart!.HeaderParts) {
                Assert.Empty(header.Header!.Descendants<InsertedRun>());
                Assert.Empty(header.Header.Descendants<DeletedRun>());
            }
        }

        [Fact]
        public void CompareRedlineKeepsBothFootnoteReferencesWhenTheirOrderSwaps() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_redline_swapped_footnotes_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordParagraph paragraph = document.AddParagraph("First claim");
                paragraph.AddFootnote("Note A");
                paragraph.AddText(" and second claim").AddFootnote("Note B");
                document.Save();
            }

            // Same notes, references in the other order, and a changed word so the paragraph is rewritten.
            string targetPath = Path.Combine(_directoryWithFiles, "compare_redline_swapped_footnotes_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                WordParagraph paragraph = document.AddParagraph("First claims");
                paragraph.AddFootnote("Note A");
                paragraph.AddText(" and second claim").AddFootnote("Note B");
                document.Save();
            }
            using (WordprocessingDocument target = WordprocessingDocument.Open(targetPath, true)) {
                List<FootnoteReference> references = target.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>().ToList();
                long first = references[0].Id!.Value;
                references[0].Id = references[1].Id!.Value;
                references[1].Id = first;
            }

            string outputPath = Path.Combine(_directoryWithFiles, "compare_redline_swapped_footnotes_output.docx");
            WordDocumentComparer.Compare(sourcePath, targetPath, outputPath, StoryRedlineOptions);

            foreach ((bool accept, string[] notes) in new[] { (false, new[] { "Note A", "Note B" }), (true, new[] { "Note B", "Note A" }) }) {
                using WordprocessingDocument resolved = OpenResolved(outputPath, accept);
                Footnotes footnotes = resolved.MainDocumentPart!.FootnotesPart!.Footnotes!;
                string[] shown = resolved.MainDocumentPart.Document!.Body!.Descendants<FootnoteReference>()
                    .Select(reference => footnotes.Elements<Footnote>().Single(note => note.Id?.Value == reference.Id?.Value).InnerText.Trim())
                    .ToArray();
                Assert.Equal(notes, shown);
            }

            AssertValidRedline(outputPath);
        }

        private static HeaderPart SectionHeaderPart(WordprocessingDocument document, int sectionIndex) {
            MainDocumentPart main = document.MainDocumentPart!;
            List<SectionProperties> sections = main.Document!.Body!.Descendants<SectionProperties>().ToList();
            for (int index = sectionIndex; index >= 0; index--) {
                HeaderReference? reference = sections[index].Elements<HeaderReference>().FirstOrDefault(item => (item.Type?.Value ?? HeaderFooterValues.Default) == HeaderFooterValues.Default);
                if (reference?.Id?.Value is string id) return (HeaderPart)main.GetPartById(id);
            }

            throw new InvalidOperationException("No default header for section " + sectionIndex + ".");
        }

        private static void CreateSectionHeaderDocument(string path, string headerText) {
            using WordDocument document = WordDocument.Create(path);
            document.AddParagraph("First section body");
            document.PageSetup.Header!.AddParagraph(headerText);
            WordSection second = document.AddSection();
            second.AddParagraph("Second section body");
            second.PageSetup.Header!.AddParagraph(headerText);
            document.Save();
        }

        private void AssertValidRedline(string path) {
            using WordDocument redline = WordDocument.Load(path, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            var errors = redline.ValidateDocument();
            Assert.True(errors.Count == 0, FormatValidationErrors(errors));
        }

        /// <summary>The redline with every revision accepted or rejected by OfficeIMO, read back with the Open XML SDK.</summary>
        private static WordprocessingDocument OpenResolved(string path, bool accept) {
            using WordDocument document = WordDocument.Load(new MemoryStream(File.ReadAllBytes(path)));
            if (accept) document.AcceptRevisions();
            else document.RejectRevisions();
            return WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        }

        private static string[] BodyText(WordprocessingDocument document) =>
            document.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Select(paragraph => paragraph.InnerText).Where(text => text.Length > 0).ToArray();

        /// <summary>The non-empty paragraph texts of the header or footer a section shows, following inheritance from earlier sections.</summary>
        private static string[] SectionStoryText<TReference>(WordprocessingDocument document, int sectionIndex, HeaderFooterValues type) where TReference : HeaderFooterReferenceType {
            MainDocumentPart main = document.MainDocumentPart!;
            List<SectionProperties> sections = main.Document!.Body!.Descendants<SectionProperties>().ToList();
            for (int index = sectionIndex; index >= 0; index--) {
                TReference? reference = sections[index].Elements<TReference>().FirstOrDefault(item => (item.Type?.Value ?? HeaderFooterValues.Default) == type);
                if (reference?.Id?.Value is string id) {
                    OpenXmlPartRootElement root = (OpenXmlPartRootElement)main.GetPartById(id).RootElement!;
                    return root.Descendants<Paragraph>().Select(paragraph => paragraph.InnerText).Where(text => text.Length > 0).ToArray();
                }
            }

            return Array.Empty<string>();
        }
    }
}
