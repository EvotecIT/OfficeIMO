using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_FindAndReplaceAllHonourRegularExpressionMode() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Order 12 items").AddText(" and 7 ITEMS");
            document.AddParagraph("3items stay");
            var options = new OfficeTextSearchOptions { MatchMode = OfficeTextMatchMode.RegularExpression, WholeWords = true };

            Assert.Equal(2, document.Find(@"\d+ items", options).MatchCount);
            Assert.Equal(2, document.ReplaceAll(@"(\d+) items", "$1 pieces", options));
            Assert.Equal(1, document.Find("12 pieces and 7 pieces").MatchCount);
            Assert.Equal(1, document.Find("3items stay").MatchCount);

            options.MatchCase = true;
            Assert.Equal(0, document.Find("PIECES", options).MatchCount);
        }

        [Fact]
        public void Test_ScopedRegularExpressionReplaceMatchesAcrossRunsAndWholeWords() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Order ").AddText("12");
            document.AddParagraph("cats and cat");
            var regex = new OfficeTextSearchOptions { MatchMode = OfficeTextMatchMode.RegularExpression };
            var wholeWords = new OfficeTextSearchOptions { MatchMode = OfficeTextMatchMode.RegularExpression, WholeWords = true };

            Assert.Equal(1, WordDocument.ReplaceAll(document.Paragraphs, @"^Order (\d+)$", "Ticket $1", regex));
            Assert.Equal(2, WordDocument.ReplaceAll(document.Paragraphs, "cat|cats", "pet", wholeWords));

            Assert.Equal(1, document.Find("Ticket 12").MatchCount);
            Assert.Equal(1, document.Find("pet and pet").MatchCount);
        }

        [Fact]
        public void Test_DocumentFindAndReplace() {
            string filePath = Path.Combine(_directoryWithFiles, "SimpleWordDocumentSearchFunctionality.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test Section");

                document.Paragraphs[0].AddComment("This is my comment", "Przemysław", "PK");

                document.AddParagraph("Test Section - another line");

                document.Paragraphs[1].AddComment("More comments", "Przemysław", "PK");

                document.AddParagraph("This is a text ").AddText("more text").AddText(" even longer text").AddText(" and Even longer right?");

                document.AddParagraph("this is a text ").AddText("more text 1").AddText(" even longer text 1").AddText(" and Even longer right?");

                // we now ensure that we add bold to complicate the search
                document.Paragraphs[9].Bold = true;
                document.Paragraphs[10].Bold = true;

                var listFound = document.Find("Test Section");
                Assert.Equal(2, listFound.MatchCount);
                Assert.Equal(2, listFound.BodyParagraphs.Count);

                var replacedCount = document.ReplaceAll("Test Section", "Production Section");
                Assert.True(replacedCount == 2);

                // should be 0 because it stretches over 2 paragraphs
                var replacedCount1 = document.ReplaceAll("This is a text more text", "Shorter text");
                Assert.True(replacedCount1 == 2);

                document.CleanupDocument();

                // cleanup should merge paragraphs making it easier to find and replace text
                // this only works for same formatting though
                // may require improvement in the future to ignore formatting completely, but then it's a bit tricky which formatting to apply
                var replacedCount2 = document.ReplaceAll("This is a text more text", "Shorter text");
                Assert.True(replacedCount2 == 0);

                var replacedCount3 = document.ReplaceAll("even longer", "not longer");
                Assert.True(replacedCount3 == 4);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "SimpleWordDocumentSearchFunctionality.docx"))) {

                Assert.True(document.Paragraphs[0].Text == "Production Section");

                var table = document.AddTable(3, 3);
                table.Rows[0].Cells[0].Paragraphs[0].AddText("Test Section");
                table.Rows[0].Cells[1].Paragraphs[0].AddText("Test Section");
                table.Rows[0].Cells[2].Paragraphs[0].AddText("Test ").AddText("Sect").AddText("ion");

                _ = document.PageSetup.Header;

                var header = document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
                var tableInHeader = document.AddTable(3, 3);
                tableInHeader.Rows[0].Cells[0].Paragraphs[0].AddText("Prod Section");
                tableInHeader.Rows[0].Cells[1].Paragraphs[0].AddText("Prod Section");
                tableInHeader.Rows[0].Cells[2].Paragraphs[0].AddText("Prod ").AddText("Sect").AddText("ion");

                var footer = document.PageSetup.GetFooter(OfficeHeaderFooterKind.Default);
                var tableInFooter = document.AddTable(3, 3);
                tableInFooter.Rows[0].Cells[0].Paragraphs[0].AddText("Prod Section");
                tableInFooter.Rows[0].Cells[1].Paragraphs[0].AddText("Prod Section");
                tableInFooter.Rows[0].Cells[2].Paragraphs[0].AddText("Prod ").AddText("Sect").AddText("ion");

                document.CleanupDocument();

                var listFound1 = document.Find("Test Section");
                Assert.True(listFound1.Paragraphs.Count == 3);

                var listFound2 = document.Find("Prod Section");
                Assert.True(listFound2.Paragraphs.Count == 6);

                var replacedCount = document.ReplaceAll("Prod Section", "Production Section");
                Assert.True(replacedCount == 6);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "SimpleWordDocumentSearchFunctionality.docx"))) {



                document.Save();
            }
        }

        [Fact]
        public void Test_DocumentRegexFind() {
            string filePath = Path.Combine(_directoryWithFiles, "RegexWordDocument.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Item 123");
                document.AddParagraph("Item 456");
                document.AddParagraph("Different 789");

                var regex = new Regex(@"Item \d{3}");
                var result = document.Find(regex);

                Assert.Equal(2, result.MatchCount);
                Assert.Equal(2, result.BodyParagraphs.Count);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var regex = new Regex(@"Item \d{3}");
                var result = document.Find(regex);

                Assert.Equal(2, result.MatchCount);
                Assert.Equal(2, result.BodyParagraphs.Count);
            }
        }

        [Fact]
        public void DocumentSearchAndReplace_VisitsLaterAndSharedHeaderFooterStoriesOnce() {
            using var source = WordDocument.Create();
            var later = source.AddSection();
            var shared = source.AddSection();
            source.Sections[0].PageSetup.Header.AddParagraph("Unrelated first header");
            later.PageSetup.Header.AddParagraph("TOKEN later header");
            later.PageSetup.Header.Edit(source, header => header.Append(new Table(new TableProperties(), new TableGrid(new GridColumn()),
                new TableRow(new TableCell(new Paragraph(new Run(new Text("TOKEN header table"))))))));
            later.PageSetup.Footer.AddParagraph("TO").AddText("KEN later footer").Bold();
            // A second explicit reference to the same part must not count as a second story.
            HeaderReference laterHeader = WordPartXml.SectionProperties(later).Elements<HeaderReference>().Single();
            WordPartXml.EditSectionProperties(shared, properties => properties.AddChild(laterHeader.CloneNode(true), true));

            using var input = new MemoryStream();
            source.Save(input);
            input.Position = 0;
            using var document = WordDocument.Load(input, new WordLoadOptions { PersistenceMode = OfficeDocumentPersistenceMode.Explicit });

            Table HeaderTable() => WordPartXml.Headers(document).SelectMany(header => header.Descendants<Table>()).Single();
            Assert.Null(HeaderTable().Descendants<TableCell>().Single().TableCellProperties);
            string originalTable = HeaderTable().OuterXml;
            Assert.Equal(0, document.Find("missing").MatchCount);
            Assert.Equal(originalTable, HeaderTable().OuterXml);

            foreach (WordSearchResult result in new[] { document.Find("TOKEN"), document.Find(new Regex("^TOKEN")) }) {
                Assert.Equal(3, result.MatchCount);
                Assert.Equal(new[] { "TOKEN later header", "TOKEN header table" },
                    result.DefaultHeaderParagraphs.Select(paragraph => paragraph.Text));
                Assert.Equal("TO", Assert.Single(result.DefaultFooterParagraphs).Text);
            }
            Assert.Equal(3, document.Sections[2].Find("TOKEN").MatchCount);
            // Keep the original token in the replacement so a duplicate edit is observable.
            Assert.Equal(3, document.ReplaceAll("TOKEN", "TOKEN filled"));
            Assert.Null(HeaderTable().Descendants<TableCell>().Single().TableCellProperties);

            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var reopened = WordDocument.Load(output, new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            var reopenedResult = reopened.Find("TOKEN");
            Assert.Equal(3, reopenedResult.MatchCount);
            Assert.Equal(new[] { "TOKEN filled later header", "TOKEN filled header table" },
                reopenedResult.DefaultHeaderParagraphs.Select(paragraph => paragraph.Text));
            Assert.Equal("TOKEN filled later footer",
                string.Concat(reopened.Sections[1].PageSetup.Footer.Paragraphs.Select(paragraph => paragraph.Text)));
        }

        [Fact]
        public void DocumentSearchAndReplace_VisitsOrdinaryNotesAsSeparateStories() {
            using var source = WordDocument.Create();
            source.AddParagraph("First reference").AddFootnote("TOKEN alpha");
            source.AddParagraph("Second reference").AddFootnote("beta TOKEN");
            source.AddParagraph("Endnote reference").AddEndnote("TOKEN endnote");
            WordPartXml.EditFootnotes(source, footnotes => {
                var separator = footnotes.Elements<Footnote>().First(note => note.Type?.Value == FootnoteEndnoteValues.Separator);
                separator.Elements<Paragraph>().Single().Append(new Run(new Text("TOKEN separator")));
                footnotes.Elements<Footnote>().Single(note => note.InnerText.Contains("TOKEN alpha"))
                    .Append(new Table(new TableProperties(), new TableGrid(new GridColumn()),
                        new TableRow(new TableCell(new Paragraph(new Run(new Text("TOKEN table")))))));
            });

            using var input = new MemoryStream();
            source.Save(input);
            input.Position = 0;
            using var document = WordDocument.Load(input, new WordLoadOptions { PersistenceMode = OfficeDocumentPersistenceMode.Explicit });

            string originalTable = WordPartXml.Footnotes(document)!.Descendants<Table>().Single().OuterXml;
            Assert.Equal(0, document.Find("missing").MatchCount);
            Assert.Equal(originalTable, WordPartXml.Footnotes(document)!.Descendants<Table>().Single().OuterXml);

            foreach (WordSearchResult result in new[] { document.Find("TOKEN"), document.Find(new Regex("TOKEN")) }) {
                Assert.Equal(4, result.MatchCount);
                Assert.Equal(new[] { "TOKEN alpha", "TOKEN table", "beta TOKEN", "TOKEN endnote" },
                    result.Paragraphs.Select(paragraph => paragraph.Text));
            }
            Assert.Equal(0, document.ReplaceAll("alphabeta", "unexpected"));
            Assert.Equal(4, document.ReplaceAll("TOKEN", "filled"));

            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var reopened = WordDocument.Load(output, new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            Assert.Equal(new[] { "filled alpha", "filled table", "beta filled", "filled endnote" },
                reopened.Find("filled").Paragraphs.Select(paragraph => paragraph.Text));
            var reopenedFootnotes = WordPartXml.Footnotes(reopened)!;
            Assert.Contains("TOKEN separator", reopenedFootnotes.InnerText);
            Assert.Null(reopenedFootnotes.Descendants<TableCell>().Single().TableCellProperties);
        }

        [Fact]
        public void DocumentSearchAndReplace_ReachNestedTablesInBodyAndHeaders() {
            using var document = WordDocument.Create();
            WordTable outer = document.AddTable(1, 1);
            outer.Rows[0].Cells[0].Paragraphs[0].Text = "TOKEN outer";
            WordTable inner = outer.Rows[0].Cells[0].AddTable(1, 1);
            inner.Rows[0].Cells[0].Paragraphs[0].Text = "TOKEN inner";
            inner.Rows[0].Cells[0].AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "TOKEN deepest";
            // A nested table can also sit inside a block content control in the cell.
            outer.Rows[0].Cells[0].Edit(cellXml => cellXml.Append(new SdtBlock(new SdtContentBlock(
                new Table(new TableGrid(new GridColumn()),
                    new TableRow(new TableCell(new Paragraph(
                        new Run(new Text("TOKEN wrapped"))))))))));
            WordTable headerTable = document.Sections[0].PageSetup.Header.AddTable(1, 1);
            headerTable.Rows[0].Cells[0].AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "TOKEN header inner";

            WordSearchResult result = document.Find("TOKEN");
            Assert.Equal(5, result.MatchCount);
            Assert.Equal(new[] { "TOKEN outer", "TOKEN inner", "TOKEN deepest", "TOKEN wrapped" }, result.TableParagraphs.Select(paragraph => paragraph.Text));
            Assert.Equal("TOKEN header inner", Assert.Single(result.DefaultHeaderParagraphs).Text);
            Assert.Equal(5, document.Find(new Regex("^TOKEN")).MatchCount);

            Assert.Equal(5, document.ReplaceAll("TOKEN", "DONE"));
            Assert.Equal("DONE deepest", inner.Rows[0].Cells[0].NestedTables.Single().Rows[0].Cells[0].Paragraphs[0].Text);
            Assert.Equal(0, document.Find("TOKEN").MatchCount);
        }

        [Fact]
        public void Test_FindAndReplace_WithNewLines() {
            string filePath = Path.Combine(_directoryWithFiles, "FindAndReplaceNewLines.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Before KEY After");
                paragraph.Bold();

                var replaced = document.ReplaceAll("KEY", "Line1\nLine2");

                Assert.Equal(1, replaced);
                Assert.Equal("Before Line1\nLine2 After", paragraph.Text);

                var run = paragraph.GetRuns().First();
                Assert.NotNull(run.Break);
                Assert.True(paragraph.Bold);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var paragraph = document.Paragraphs[0];
                Assert.Equal("Before Line1\nLine2 After", paragraph.Text);

                var run = paragraph.GetRuns().First();
                Assert.NotNull(run.Break);
                Assert.True(paragraph.Bold);
            }
        }

        [Fact]
        public void FindAndReplace_PreservesRunsOnContainedMatches() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Before ");
            paragraph.AddText("KEY").Bold();
            paragraph.AddText(" after");

            int replaced = document.ReplaceAll("KEY", "VALUE", new OfficeTextSearchOptions { MatchCase = true });

            Assert.Equal(1, replaced);
            Assert.Equal("Before VALUE after", string.Concat(paragraph.Xml().Descendants<Text>().Select(text => text.Text)));
            var runs = paragraph.Xml().Elements<Run>().ToList();
            Assert.Equal(3, runs.Count);
            Assert.NotNull(runs[1].RunProperties?.Bold);
        }

        [Fact]
        public void FindAndReplace_RetainsCrossParagraphFallback() {
            using WordDocument document = WordDocument.Create();
            WordParagraph first = document.AddParagraph("TO TO");
            WordParagraph second = document.AddParagraph("KEN KEN");
            WordParagraph third = document.AddParagraph("Token TTOKEN");

            int replaced = document.ReplaceAll("TOKEN", "TOKEN filled");

            Assert.Equal(3, replaced);
            Assert.Equal("TO TOKEN filled", first.Text);
            Assert.Equal(" KEN", second.Text);
            Assert.Equal("TOKEN filled TTOKEN filled", third.Text);
        }

        [Fact]
        public void FindAndReplace_RetainsOrdinalFallbackAcrossThreeRuns() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Alpha");
            paragraph.AddText(string.Empty);
            paragraph.AddText("Beta");

            int replaced = document.ReplaceAll("AlphaBeta", "Joined", new OfficeTextSearchOptions { MatchCase = true });

            Assert.Equal(1, replaced);
            Assert.Equal("Joined", paragraph.Text);
        }
    
        [Fact]
        public void ReplaceAll_FindsTextWrittenSinceThePreviousCall() {
            using WordDocument document = WordDocument.Create();
            WordParagraph first = document.AddParagraph("{name} and {place}");
            WordParagraph second = document.AddParagraph("nothing");

            Assert.Equal(1, document.ReplaceAll("{name}", " {place} "));
            Assert.Equal(2, document.ReplaceAll("{place}", "Oslo"));
            second.Text = "{name}";
            document.AddParagraph("{name}");
            Assert.Equal(2, document.ReplaceAll("{name}", "Ada"));
            document.ToBytes();
            second.Remove();
            Assert.Equal(1, document.ReplaceAll("Ada", "Eve"));

            Assert.Equal(new[] { " Oslo  and Oslo", "Eve" }, document.Paragraphs.Select(paragraph => paragraph.Text));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ReplaceAll_ReplacesSelectedHyperlinkPropertiesOnce(bool withHeader) {
            using WordDocument document = WordDocument.Create();
            if (withHeader) document.PageSetup.Header.AddBookmarkLink("Header jump", "Old-target", new WordHyperlinkOptions { Tooltip = "Old header tip" });
            document.AddBookmark("Old-target");
            document.AddHyperlink("Old site", new Uri("https://old.example.com/page"), new WordHyperlinkOptions { Tooltip = "Old tip" });
            document.AddBookmarkLink("Old jump", "Old-target", new WordHyperlinkOptions { Tooltip = "Old anchor tip" });

            Assert.Equal(2, document.ReplaceAll("Old", "Older Old"));
            Assert.Equal("https://old.example.com/page", document.Hyperlinks[0].Uri!.OriginalString);
            Assert.Equal("Old-target", document.Hyperlinks[1].Anchor);

            int replaced = document.ReplaceAll("old", "new", new WordTextSearchOptions {
                IncludeHyperlinkAddresses = true, IncludeHyperlinkAnchors = true, IncludeHyperlinkTooltips = true
            });

            Assert.Equal(withHeader ? 11 : 9, replaced);
            Assert.Equal("newer new site", document.Hyperlinks[0].Text);
            Assert.Equal("https://new.example.com/page", document.Hyperlinks[0].Uri!.OriginalString);
            Assert.Equal("new tip", document.Hyperlinks[0].Tooltip);
            Assert.Equal("new-target", document.Hyperlinks[1].Anchor);
            Assert.Equal("new anchor tip", document.Hyperlinks[1].Tooltip);
            Assert.Equal("new-target", Assert.Single(document.Bookmarks).Name);
            if (withHeader) {
                WordHyperlink header = Assert.Single(document.PageSetup.Header.ParagraphsHyperlinks).Hyperlink!;
                Assert.Equal("new-target", header.Anchor);
                Assert.Equal("new header tip", header.Tooltip);
            }
        }
}
}
