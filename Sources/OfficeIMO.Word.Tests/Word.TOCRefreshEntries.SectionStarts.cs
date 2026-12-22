using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        // A paragraph's w:sectPr ends its section, and its w:type says how that section started. Whether the section
        // after the break starts on a new page comes from the next w:sectPr: the next paragraph's, or the body's own.
        [Theory]
        [InlineData("continuous", null, 2)]
        [InlineData(null, "continuous", 1)]
        [InlineData("continuous", "nextPage", 2)]
        [InlineData("continuous", "oddPage", 2)]
        [InlineData("continuous", "evenPage", 2)]
        [InlineData(null, "nextColumn", 1)]
        public void Test_TableOfContent_RefreshEntriesTakesSectionBreakPagesFromTheFollowingSection(
            string? endingSectionType, string? followingSectionType, int expectedPage) {
            using WordDocument document = WordDocument.Create();
            WordTableOfContents toc = document.AddTableOfContents(minLevel: 1, maxLevel: 1);
            AddSectionBreakParagraph(document, endingSectionType);
            document.AddParagraph("Heading").Style(WordParagraphStyle.Heading1);
            SetFinalSectionType(document, followingSectionType);

            WordTableOfContentsRefreshReport report = toc.Refresh();

            Assert.Equal(expectedPage, Assert.Single(report.Entries).PageNumber);

            document.UpdateFields(new WordFieldUpdateOptions { TablesOfContentsOnly = true });

            Assert.Equal(expectedPage, ReadTocEntryPages(document.TableOfContents!.Xml())["Heading"]);
        }

        [Fact]
        public void Test_TableOfContent_RefreshEntriesCountsSectionStartsAlongsideExplicitPageBreaks() {
            using WordDocument document = WordDocument.Create();
            WordTableOfContents toc = document.AddTableOfContents(minLevel: 1, maxLevel: 1);
            document.AddParagraph("One").Style(WordParagraphStyle.Heading1);
            AddSectionBreakParagraph(document, "continuous");
            // The second section has no type, so it starts on a new page.
            document.AddParagraph("Two").Style(WordParagraphStyle.Heading1);
            document.AddPageBreak();
            document.AddParagraph("Three").Style(WordParagraphStyle.Heading1);
            AddSectionBreakParagraph(document, null);
            // The third section is continuous.
            document.AddParagraph("Four").Style(WordParagraphStyle.Heading1);
            WordParagraph five = document.AddParagraph("Five").Style(WordParagraphStyle.Heading1);
            five.Edit(_ => (_.ParagraphProperties ??= new ParagraphProperties()).PageBreakBefore = new PageBreakBefore());
            AddSectionBreakParagraph(document, "continuous");
            // The last section starts on an odd page.
            document.AddParagraph("Six").Style(WordParagraphStyle.Heading1);
            SetFinalSectionType(document, "oddPage");

            WordTableOfContentsRefreshReport report = toc.Refresh();

            Assert.Equal(new[] { "One", "Two", "Three", "Four", "Five", "Six" }, report.Entries.Select(_ => _.Text).ToArray());
            Assert.Equal(new[] { 1, 2, 3, 3, 4, 5 }, report.Entries.Select(_ => _.PageNumber).ToArray());

            document.UpdateFields(new WordFieldUpdateOptions { TablesOfContentsOnly = true });

            Dictionary<string, int> pages = ReadTocEntryPages(document.TableOfContents!.Xml());
            Assert.Equal(new[] { "One", "Two", "Three", "Four", "Five", "Six" }, pages.Keys.ToArray());
            Assert.Equal(new[] { 1, 2, 3, 3, 4, 5 }, pages.Values.ToArray());
        }

        [Fact]
        public void Test_TableOfContent_RefreshIndexTakesSectionBreakPagesFromTheFollowingSection() {
            using WordDocument document = WordDocument.Create();
            WordTableOfContents index = document.AddTableOfContents();
            AddIndexEntryParagraph(document, "Alpha topic", " XE \"Alpha\" ");
            AddSectionBreakParagraph(document, "continuous");
            // The second section has no type, so it starts on a new page.
            AddIndexEntryParagraph(document, "Beta topic", " XE \"Beta\" ");
            AddSectionBreakParagraph(document, null);
            // The last section is continuous.
            AddIndexEntryParagraph(document, "Gamma topic", " XE \"Gamma\" ");
            SetFinalSectionType(document, "continuous");

            WordIndexRefreshReport report = index.RefreshIndex();

            Assert.Equal(new[] { "Alpha", "Beta", "Gamma" }, report.Entries.Select(_ => _.Term).ToArray());
            Assert.Equal(new[] { 1, 2, 2 }, report.Entries.Select(_ => Assert.Single(_.PageNumbers)).ToArray());
        }
    }
}
