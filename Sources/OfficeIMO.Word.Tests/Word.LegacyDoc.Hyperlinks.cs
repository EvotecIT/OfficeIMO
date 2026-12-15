using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHyperlinkDisplayBookmarksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph bodyParagraph = document.AddParagraph("Body ");
                    bodyParagraph.AddHyperlink("placeholder", new Uri("https://officeimo.net/body-bookmark"), new WordHyperlinkOptions { ApplyStyle = true });
                    ReplaceHyperlinkDisplayWithBookmark(bodyParagraph, "71", "BodyHyperlinkBookmark", "BodyMarked");

                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordParagraph cellParagraph = table.Rows[0].Cells[0].AddParagraph("Cell ", removeExistingParagraphs: true);
                    cellParagraph.AddHyperlink("placeholder", new Uri("mailto:cell-bookmark@example.org"), new WordHyperlinkOptions { ApplyStyle = true });
                    ReplaceHyperlinkDisplayWithBookmark(cellParagraph, "72", "CellHyperlinkBookmark", "CellMarked");

                    _ = document.PageSetup.Header;
                    WordSection section = document.Sections[0];
                    WordParagraph headerParagraph = section.PageSetup.Header.AddParagraph("Header ");
                    headerParagraph.AddHyperlink("placeholder", new Uri("https://officeimo.net/header-bookmark"), new WordHyperlinkOptions { ApplyStyle = true });
                    ReplaceHyperlinkDisplayWithBookmark(headerParagraph, "73", "HeaderHyperlinkBookmark", "HeaderMarked");

                    WordParagraph footerParagraph = section.PageSetup.Footer.AddParagraph("Footer ");
                    footerParagraph.AddHyperlink("placeholder", new Uri("mailto:footer-bookmark@example.org"), new WordHyperlinkOptions { ApplyStyle = true });
                    ReplaceHyperlinkDisplayWithBookmark(footerParagraph, "74", "FooterHyperlinkBookmark", "FooterMarked");

                    WordParagraph noteReferences = document.AddParagraph("Notes ");
                    WordParagraph footnoteReference = noteReferences.AddFootnote("footnote placeholder").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.Footnote!.Paragraphs![1];
                    footnoteBody.AddHyperlink("placeholder", new Uri("https://officeimo.net/footnote-bookmark"), new WordHyperlinkOptions { ApplyStyle = true });
                    ReplaceHyperlinkDisplayWithBookmark(footnoteBody, "75", "FootnoteHyperlinkBookmark", "FootnoteMarked");

                    WordParagraph endnoteReference = noteReferences.AddEndnote("endnote placeholder").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.Endnote!.Paragraphs![1];
                    endnoteBody.AddHyperlink("placeholder", new Uri("mailto:endnote-bookmark@example.org"), new WordHyperlinkOptions { ApplyStyle = true });
                    ReplaceHyperlinkDisplayWithBookmark(endnoteBody, "76", "EndnoteHyperlinkBookmark", "EndnoteMarked");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                AssertBookmarkRoundTrip(reloaded, "BodyHyperlinkBookmark");
                AssertBookmarkRoundTrip(reloaded, "CellHyperlinkBookmark");
                AssertBookmarkRoundTrip(reloaded, "HeaderHyperlinkBookmark");
                AssertBookmarkRoundTrip(reloaded, "FooterHyperlinkBookmark");
                AssertBookmarkRoundTrip(reloaded, "FootnoteHyperlinkBookmark");
                AssertBookmarkRoundTrip(reloaded, "EndnoteHyperlinkBookmark");

                Assert.Contains(DistinctHyperlinks(reloaded.Hyperlinks), link => GetHyperlinkText(ReadHyperlinkXml(link)) == "BodyMarked");
                Assert.Contains(
                    DistinctHyperlinks(Assert.Single(reloaded.Tables).Rows[0].Cells[0].Paragraphs.SelectMany(paragraph => paragraph.GetRuns()).Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "CellMarked");

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                Assert.Contains(
                    DistinctHyperlinks(reloadedSection.PageSetup.Header.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()).Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "HeaderMarked");
                Assert.Contains(
                    DistinctHyperlinks(reloadedSection.PageSetup.Footer.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()).Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "FooterMarked");

                WordFootnote footnote = Assert.Single(reloaded.Footnotes);
                Assert.Contains(
                    DistinctHyperlinks(footnote.Paragraphs!.Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "FootnoteMarked");

                WordEndnote endnote = Assert.Single(reloaded.Endnotes);
                Assert.Contains(
                    DistinctHyperlinks(endnote.Paragraphs!.Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "EndnoteMarked");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        private static void ReplaceHyperlinkDisplayWithBookmark(WordParagraph paragraph, string id, string name, string text) {
            paragraph.Edit(markup => {
                Hyperlink hyperlink = markup.Descendants<Hyperlink>().Single();
                hyperlink.RemoveAllChildren();
                hyperlink.Append(
                    new BookmarkStart { Id = id, Name = name },
                    new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve }),
                    new BookmarkEnd { Id = id });
            });
        }

        private static void AssertBookmarkRoundTrip(WordDocument document, string bookmarkName) {
            Assert.Contains(document.Bookmarks, bookmark => bookmark.Name == bookmarkName);
        }
    }
}
