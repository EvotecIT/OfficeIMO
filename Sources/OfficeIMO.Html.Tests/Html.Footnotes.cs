using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public class HtmlFootnotes {
        [Fact]
        public void FootnotesRoundTrip() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Hello").AddFootnote("footnote text");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeFootnotes = true });

            Assert.Contains("<sup", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("footnote text", html, StringComparison.OrdinalIgnoreCase);

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            var footNotes = roundTrip.Footnotes;
            Assert.NotNull(footNotes);
            Assert.True(footNotes!.Count >= 1);
            var footnote = footNotes![0];
            Assert.True(footnote.Paragraphs!.Count > 1);
            Assert.Equal("footnote text", footnote.Paragraphs![1].Text);

            string html2 = roundTrip.ToHtml(new WordHtmlExportOptions { IncludeFootnotes = true });
            Assert.Contains("footnote text", html2, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void FootnotesRoundTripMultipleParagraphs() {
            using var doc = WordDocument.Create();
            var noteReference = doc.AddParagraph("Hello").AddFootnote("First paragraph").Paragraph;
            noteReference.Footnote!.Paragraphs!.Last().AddParagraph("Second paragraph");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeFootnotes = true });

            // The footnote text style spaces its lines singly, so the paragraphs can carry a line height.
            Assert.Matches("<p[^>]*>First paragraph</p><p[^>]*>Second paragraph <a href=\"#fnref1\"", html);

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            var footnote = Assert.Single(roundTrip.Footnotes);
            var texts = footnote.Paragraphs!.Skip(1).Select(paragraph => paragraph.Text).ToArray();
            Assert.Equal(new[] { "First paragraph", "Second paragraph" }, texts);
        }

        [Fact]
        public void LegacyFootnoteIsCapturedAlongsideUnreferencedDpubContent() {
            const string html = """
                <p>Body<sup><a href="#legacy">1</a></sup></p>
                <section class="footnotes">
                  <ol>
                    <li id="legacy"><p>Legacy footnote text.</p><p><a href="#nested">Nested call</a></p></li>
                    <li id="nested"><p>Nested target text.</p></li>
                    <li id="details"><p>Details remain in the body.</p></li>
                    <li id="dpub" role="doc-footnote"><p>Unreferenced DPUB text.</p><p><a href="#details">See details</a></p></li>
                  </ol>
                </section>
                """;

            using var document = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            var note = Assert.Single(document.Footnotes);
            Assert.Contains(note.Paragraphs!, paragraph => paragraph.Text == "Legacy footnote text.");
            Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Nested target text.");
            Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Details remain in the body.");
            Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Unreferenced DPUB text.");
            Assert.Contains(document.Paragraphs, paragraph => paragraph.Hyperlink?.Text == "See details");
            Assert.DoesNotContain(document.Paragraphs, paragraph => paragraph.Text == "Legacy footnote text.");
        }

        [Fact]
        public void FootnotesCanBeOmitted() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Hello").AddFootnote("omitted note");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeFootnotes = false });

            Assert.DoesNotContain("<sup", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("omitted note", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void EndnotesRoundTrip() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Hello").AddEndnote("endnote text");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeEndnotes = true });

            Assert.Contains("href=\"#en1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("class=\"endnotes\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("endnote text", html, StringComparison.OrdinalIgnoreCase);

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            var endNotes = roundTrip.Endnotes;
            Assert.NotNull(endNotes);
            var endNote = Assert.Single(endNotes);
            Assert.True(endNote.Paragraphs!.Count > 1);
            Assert.Equal("endnote text", endNote.Paragraphs![1].Text);

            string html2 = roundTrip.ToHtml(new WordHtmlExportOptions { IncludeEndnotes = true });
            Assert.Contains("class=\"endnotes\"", html2, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("endnote text", html2, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void EndnotesCanBeOmitted() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Hello").AddEndnote("hidden endnote");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeEndnotes = false });

            Assert.DoesNotContain("href=\"#en", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("class=\"endnotes\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("hidden endnote", html, StringComparison.OrdinalIgnoreCase);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void NestedNotesAreDiscoveredBeforeEitherSectionIsEmitted(bool outerEndnote, bool innerEndnote) {
            using var doc = WordDocument.Create();
            var outer = outerEndnote ? doc.AddParagraph("Source").AddEndnote("Outer").Paragraph :
                doc.AddParagraph("Source").AddFootnote("Outer").Paragraph;
            var paragraph = outerEndnote ? outer.Endnote!.Paragraphs!.Last() : outer.Footnote!.Paragraphs!.Last();
            if (innerEndnote) paragraph.AddEndnote("Nested note");
            else paragraph.AddFootnote("Nested note");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeFootnotes = true, IncludeEndnotes = true });
            string target = (innerEndnote ? "en" : "fn") + (innerEndnote == outerEndnote ? "2" : "1");
            Assert.Contains("href=\"#" + target + "\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("id=\"" + target + "\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Nested note", html, StringComparison.Ordinal);
        }
    }
}

