using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO;
using OfficeIMO.Word;
using Xunit;
using Path = System.IO.Path;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_Range_ReplaceAcrossWordAuthoredRunsKeepsFirstCharacterFormatting() {
            // Word wrote "This is 2" / superscript "nd" / " page." as separate runs.
            string filePath = CopyFixtureDoc("FieldsAndSections.docx");
            using (WordDocument document = WordDocument.Load(filePath)) {
                WordRange range = Assert.Single(document.Find("nd page").Ranges);
                Assert.Equal("nd page", range.Text);
                range.Replace("nd edition");
                Assert.Equal("nd edition", range.Text);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                Paragraph paragraph = WordPartXml.Body(document).Elements<Paragraph>()
                    .Single(p => p.InnerText.Contains("edition"));
                Assert.Equal("This is 2nd edition.", paragraph.InnerText);
                var runs = paragraph.Elements<Run>().Where(run => run.InnerText.Length > 0).ToList();
                Assert.Equal(new[] { "This is 2", "nd edition", "." }, runs.Select(run => run.InnerText));
                Assert.Null(runs[0].RunProperties?.VerticalTextAlignment);
                Assert.Equal(VerticalPositionValues.Superscript, runs[1].RunProperties!.VerticalTextAlignment!.Val!.Value);
                Assert.Null(runs[2].RunProperties?.VerticalTextAlignment);
            }
        }

        [Fact]
        public void Test_Range_RegexReplaceAllSubstitutesGroupsInEveryStory() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeRegexReplace.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph body = document.AddParagraph("Order 1");
                body.AddText("2-3").Bold();
                body.AddText("4 shipped");
                body.AddFootnote("Note 11-22");
                WordTable table = document.AddTable(1, 1);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell 56-78";
                document.PageSetup.Header.AddParagraph("Header 90-12");

                var pattern = new Regex(@"(\d+)-(\d+)");
                Assert.Equal(4, document.Find(pattern).MatchCount);
                Assert.Equal(4, document.ReplaceAll(pattern, "$2/$1"));
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                Assert.Equal("Order 34/12 shipped", WordPartXml.Body(document).Elements<Paragraph>().First().InnerText);
                Assert.Equal("Cell 78/56", document.Tables[0].Rows[0].Cells[0].Paragraphs[0].Xml().InnerText);
                Assert.Contains("Header 12/90", document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default)!.Paragraphs.Select(p => p.Xml().InnerText));
                Assert.Contains("Note 22/11", document.Footnotes.Select(note => string.Concat(note.Paragraphs!.Select(p => p.Xml().InnerText).Distinct())));
            }
        }

        [Fact]
        public void Test_Range_RegexCallbacksReplaceWithTextHyperlinksAndImages() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeRegexCallbacks.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("status: open, owner: kim");
                document.AddParagraph("See [the guide](https://evotec.xyz/guide) and [news](https://evotec.xyz/news).");
                document.AddParagraph("Logo: {{logo}}");

                Assert.Equal(2, document.ReplaceAll(new Regex(@"(?<=: )\w+"), match => match.Value.ToUpperInvariant()));
                Assert.Equal(2, document.ReplaceAll(new Regex(@"\[(.+?)\]\((.+?)\)"),
                    (match, paragraph) => paragraph.AddHyperlink(match.Groups[1].Value, new Uri(match.Groups[2].Value), new WordHyperlinkOptions { ApplyStyle = true })));
                document.Find("{{logo}}").Ranges.Single()
                    .Replace(paragraph => paragraph.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeLength.Points(40), OfficeLength.Points(20)));
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                var paragraphs = WordPartXml.Body(document).Elements<Paragraph>().ToList();
                Assert.Equal("status: OPEN, owner: KIM", paragraphs[0].InnerText);
                Assert.Equal("See the guide and news.", paragraphs[1].InnerText);
                Assert.Equal(new[] { "https://evotec.xyz/guide", "https://evotec.xyz/news" },
                    document.Hyperlinks.Select(link => link.Uri!.ToString()));
                Assert.Equal("Logo: ", paragraphs[2].InnerText);
                Assert.Single(document.Images);
            }
        }

        [Fact]
        public void Test_Range_BookmarkSpansTextAndRefFieldsFollowItsText() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeBookmarks.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph value = document.AddParagraph("The contract value is ");
                value.AddText("1,000").Bold();
                value.AddText(" EUR today.");
                document.Find("1,000 EUR").Ranges.Single().AddBookmark("Amount");
                document.AddParagraph("Total: ").AddCrossReference("Amount", WordCrossReferenceType.Bookmark);
                WordBookmark empty = document.AddParagraph("Signed by ").GetRange(10, 0).AddBookmark("Signer");

                Assert.Equal("1,000 EUR", document.Bookmarks.Single(b => b.Name == "Amount").Text);
                Assert.Contains(document.UpdateFields().Results, result => result.ResultText == "1,000 EUR");

                document.Bookmarks.Single(b => b.Name == "Amount").Text = "2,500 EUR";
                empty.Text = "Przemysław";
                Assert.Contains(document.UpdateFields().Results, result => result.ResultText == "2,500 EUR");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                var paragraphs = WordPartXml.Body(document).Elements<Paragraph>().ToList();
                Assert.Equal("The contract value is 2,500 EUR today.", paragraphs[0].InnerText);
                Assert.Equal("2,500 EUR", document.Bookmarks.Single(b => b.Name == "Amount").Text);
                Assert.Equal("Przemysław", document.Bookmarks.Single(b => b.Name == "Signer").Text);
                Assert.Equal("Signed by Przemysław", paragraphs[2].InnerText);
            }
        }

        [Fact]
        public void Test_Range_CommentAcrossParagraphsWithRichBody() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeComments.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph first = document.AddParagraph("Alpha beta");
                WordParagraph second = document.AddParagraph("gamma delta");
                WordRange range = first.GetRange(6, 4).ExtendTo(second.GetRange(0, 5));
                Assert.Equal("beta\ngamma", range.Text);
                range.AddComment(body => {
                    body.AddText("Check ");
                    body.AddText("this").Bold();
                    body.AddHyperlink(" spec", new Uri("https://evotec.xyz/spec"));
                }, "Przemysław Kłys", "PK");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                WordComment comment = Assert.Single(document.Comments);
                Assert.Equal("Check this spec", comment.Text);
                var paragraphs = WordPartXml.Body(document).Elements<Paragraph>().ToList();
                Assert.Equal("Alpha ", string.Concat(paragraphs[0].Elements().TakeWhile(e => e is not CommentRangeStart).Select(e => e.InnerText)));
                Assert.Equal("gamma", string.Concat(paragraphs[1].Elements().TakeWhile(e => e is not CommentRangeEnd).Select(e => e.InnerText)));
                Assert.Single(paragraphs[1].Descendants<CommentReference>());

                Comment stored = WordPartXml.Comments(document)!.Elements<Comment>().Single();
                Assert.Contains(stored.Descendants<Run>(), run => run.InnerText == "this" && run.RunProperties?.Bold != null);
                Hyperlink link = stored.Descendants<Hyperlink>().Single();
                Assert.Equal("https://evotec.xyz/spec", WordPartXml.MainPart(document)
                    .FirstPart(OfficeIMO.Word.OpenXml.WordPackageView.CommentsRelationshipType)!.HyperlinkTarget(link.Id!.Value!, out bool external));
                Assert.True(external);
            }
        }

        [Fact]
        public void Test_Range_HyperlinkWrapsOnlyTheRangeAndKeepsRunFormatting() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeHyperlink.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph paragraph = document.AddParagraph("Visit ");
                paragraph.AddText("Office").Bold();
                paragraph.AddText("IMO docs now");
                document.Find("OfficeIMO docs").Ranges.Single().AddHyperlink(new Uri("https://officeimo.com"));
                // Replacing all of an existing link's text replaces the link instead of nesting a new one inside it.
                document.AddParagraph("Old: ").AddHyperlink("old site", new Uri("https://example.com/old"));
                document.Find("old site").Ranges.Single().Replace(p => p.AddHyperlink("new site", new Uri("https://example.com/new")));
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                Paragraph paragraph = WordPartXml.Body(document).Elements<Paragraph>().First();
                Assert.Equal("Visit OfficeIMO docs now", paragraph.InnerText);
                Hyperlink link = paragraph.Elements<Hyperlink>().Single();
                Assert.Equal("OfficeIMO docs", link.InnerText);
                Assert.NotNull(link.Elements<Run>().First().RunProperties!.Bold);
                Assert.Equal(new[] { "https://officeimo.com/", "https://example.com/new" }, document.Hyperlinks.Select(h => h.Uri!.ToString()));
                Paragraph replaced = WordPartXml.Body(document).Elements<Paragraph>().ElementAt(1);
                Assert.Equal("Old: new site", replaced.InnerText);
                Assert.Empty(replaced.Descendants<Hyperlink>().Single().Descendants<Hyperlink>());
            }
        }

        [Fact]
        public void Test_Range_ReplacingRangesInOrderAndAcrossParagraphs() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeSequence.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("a-x-x");
                document.AddParagraph("x-b");
                document.AddParagraph("Hello wor");
                document.AddParagraph("ld again");

                foreach (WordRange range in document.Find("x").Ranges) range.Replace("long");
                WordRange world = document.Find("world").Ranges.Single();
                Assert.Equal("wor\nld", world.Text);
                world.Replace("planet");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());
                Assert.Equal(new[] { "a-long-long", "long-b", "Hello planet again" },
                    WordPartXml.Body(document).Elements<Paragraph>().Select(p => p.InnerText));
            }
        }

        [Fact]
        public void Test_Range_OnAParagraphMergedAwayFollowsItAfterAStyleOpensTheSdkPackage() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeMergedThenStyle.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph a = document.AddParagraph("a");
                WordParagraph b = document.AddParagraph("bTWO");
                WordRange two = b.GetRange(1, 3);

                a.GetRange(1, 0).ExtendTo(b.GetRange(0, 0)).Replace("+");
                document.Styles.AddParagraphStyle("Added");
                two.Replace("X");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(new[] { "a+bX" }, WordPartXml.Body(document).Elements<Paragraph>().Select(p => p.InnerText));
            }
        }

        [Fact]
        public void Test_Range_FormatReachesEveryParagraphFromTheCallback() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeFormatOpensSdk.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph first = document.AddParagraph("one");
                document.AddParagraph("two");
                WordParagraph last = document.AddParagraph("three");
                WordRange range = first.GetRange(1, 2).ExtendTo(last.GetRange(0, 3));

                range.Format(run => {
                    Assert.Equal("ne\ntwo\nthr", range.Text);
                    run.Bold();
                });
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(new[] { "ne", "two", "thr" },
                    WordPartXml.Body(document).Descendants<Run>().Where(r => r.RunProperties?.Bold != null).Select(r => r.InnerText));
            }
        }

        [Fact]
        public void Test_Range_FollowsItsParagraphThroughTwoMerges() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeTwoMerges.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph a = document.AddParagraph("a");
                WordParagraph b = document.AddParagraph("bONE");
                WordParagraph c = document.AddParagraph("c");
                WordParagraph d = document.AddParagraph("dTWO");
                WordRange two = d.GetRange(1, 3);
                Assert.Equal("TWO", two.Text);

                a.GetRange(1, 0).ExtendTo(b.GetRange(0, 0)).Replace("+");
                c.GetRange(1, 0).ExtendTo(d.GetRange(0, 0)).Replace("+");

                two.Replace("X");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(new[] { "a+bONE", "c+dX" }, WordPartXml.Body(document).Elements<Paragraph>().Select(p => p.InnerText));
            }
        }

        [Fact]
        public void Test_Range_InARemovedParagraphStaysRemoved() {
            string filePath = Path.Combine(_directoryWithFiles, "RangeRemovedParagraph.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph first = document.AddParagraph("one");
                WordParagraph middle = document.AddParagraph("two");
                WordParagraph last = document.AddParagraph("three");
                WordRange removed = middle.GetRange(0, 3);
                Assert.Equal("two", removed.Text);

                first.GetRange(3, 0).ExtendTo(last.GetRange(0, 0)).Replace("+");

                Assert.Throws<InvalidOperationException>(() => removed.Replace("X"));
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(new[] { "one+three" }, WordPartXml.Body(document).Elements<Paragraph>().Select(p => p.InnerText));
            }
        }

        [Fact]
        public void Test_Range_ReplaceAllAcrossSmartTagReplacesTheWrappedText() {
            using WordDocument document = LoadReviewMarkupDocument(
                "<w:p><w:r><w:t>A</w:t></w:r><w:smartTag w:uri=\"urn:schemas-microsoft-com:office:smarttags\" w:element=\"place\"><w:r><w:t>B</w:t></w:r></w:smartTag><w:r><w:t>C</w:t></w:r></w:p>");

            Assert.Equal(1, document.ReplaceAll(new Regex("ABC"), "X"));

            Paragraph paragraph = Assert.Single(WordPartXml.Body(document).Elements<Paragraph>());
            Assert.Equal("X", paragraph.InnerText);
            Assert.DoesNotContain("smartTag", paragraph.OuterXml, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_Range_HyperlinkOverASmartTagStylesTheWrappedRun() {
            using WordDocument document = LoadReviewMarkupDocument(
                "<w:p><w:r><w:t>A</w:t></w:r><w:smartTag w:uri=\"urn:schemas-microsoft-com:office:smarttags\" w:element=\"place\"><w:r><w:t>B</w:t></w:r></w:smartTag><w:r><w:t>C</w:t></w:r></w:p>");

            document.Find("B").Ranges.Single().AddHyperlink(new Uri("https://officeimo.com"));

            // The link takes the whole smart tag, and the run inside it gets the link's character style.
            var xml = System.Xml.Linq.XElement.Parse(WordPartXml.Body(document).OuterXml);
            System.Xml.Linq.XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            System.Xml.Linq.XElement link = Assert.Single(xml.Descendants(w + "hyperlink"));
            System.Xml.Linq.XElement run = Assert.Single(link.Descendants(w + "r"));
            Assert.Equal("B", run.Value);
            Assert.Equal("Hyperlink", run.Element(w + "rPr")?.Element(w + "rStyle")?.Attribute(w + "val")?.Value);
        }

        [Fact]
        public void Test_Range_FieldResultSpanningParagraphsIsNotEditable() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Contents ").Edit(p => p.Append(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" TOC \\o \"1-3\" ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("Entry one"))));
            WordParagraph middle = document.AddParagraph("Entry two");
            document.AddParagraph("Entry three").Edit(p => p.Append(
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }),
                new Run(new Text(" after") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve })));
            string before = WordPartXml.Body(document).InnerText;

            // The middle paragraph has no field markers of its own; its text is still the field result.
            Assert.Throws<InvalidOperationException>(() => document.Find("Entry two").Ranges.Single().Replace("x"));
            Assert.Throws<InvalidOperationException>(() => middle.GetRange().Replace("x"));
            Assert.Equal(before, WordPartXml.Body(document).InnerText);

            // Text after the field end stays editable.
            document.Find(" after").Ranges.Single().Replace(" later");
            Assert.EndsWith("Entry three later", WordPartXml.Body(document).Elements<Paragraph>().Last().InnerText, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_Range_UnsafeEditsThrowAndLeaveTextUnchanged() {
            string filePath = CopyFixtureDoc("FieldsAndSections.docx");
            using (WordDocument document = WordDocument.Load(filePath)) {
                string before = WordPartXml.Body(document).InnerText;

                // Complex field result, simple field result, and a match list that includes a field result.
                Assert.Throws<InvalidOperationException>(() => document.Find("FieldsAndSections.docx").Ranges.Single().Replace("x"));
                Assert.Throws<InvalidOperationException>(() => document.Find("Przemysław Kłys").Ranges.Single().Replace("x"));
                Assert.Throws<InvalidOperationException>(() => document.ReplaceAll(new Regex("other|Sections"), "X"));
                // An empty range right after a field result would insert into the field.
                WordParagraph fieldParagraph = document.Paragraphs.First(p => p.Text.Contains("Lets"));
                int afterField = fieldParagraph.GetRange().Text.IndexOf(" and continue", StringComparison.Ordinal);
                Assert.Throws<InvalidOperationException>(() => fieldParagraph.GetRange(afterField, 0).Replace("x"));
                // Joining paragraphs across a section break.
                WordRange page = document.Find("page.").Ranges.Last();
                WordRange section = document.Find("This is 1").Ranges.Single();
                Assert.Throws<InvalidOperationException>(() => page.ExtendTo(section).Replace("x"));
                // Word does not allow comments in headers.
                WordParagraph header = document.Sections[0].PageSetup.GetHeader(OfficeHeaderFooterKind.Default)!.Paragraphs.First(p => p.Text.Length > 0);
                Assert.Throws<InvalidOperationException>(() => header.GetRange().AddComment("x", "A", "A"));

                Assert.Equal(before, WordPartXml.Body(document).InnerText);
            }

            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Kept ").Edit(tracked => tracked.Append(new InsertedRun(new Run(new Text("inserted"))) { Id = "1", Author = "A" }));
                WordParagraph control = document.AddParagraph("Before ");
                control.AddStructuredDocumentTag("inside", tag: "cc");

                Assert.Throws<InvalidOperationException>(() => document.Find("Kept inserted").Ranges.Single().Replace("x"));
                Assert.Throws<InvalidOperationException>(() => document.Find("Before inside").Ranges.Single().Replace("x"));
                document.Find("inside").Ranges.Single().Replace("changed");
                Assert.Equal("changed", document.GetContentControl<WordStructuredDocumentTag>("cc", WordContentControlFormKey.Tag)!.Text);
            }
        }
    }
}
