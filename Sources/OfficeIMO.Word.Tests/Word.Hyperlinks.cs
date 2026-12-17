using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using SemanticComparison;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public partial class Word {

        private static Hyperlink ReadHyperlinkXml(WordHyperlink hyperlink) => WordNodeXml.Read<Hyperlink>(hyperlink.ElementNode);

        private static RunProperties? ReadHyperlinkProperties(WordHyperlink hyperlink) {
            var properties = hyperlink.PropertiesNode;
            return properties.IsNone ? null : WordNodeXml.Read<RunProperties>(properties);
        }

        [Fact]
        public void Test_CreatingWordWithHyperlinks() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "HyperlinksTests.docx"))) {
                Assert.True(document.Paragraphs.Count == 0);
                Assert.True(document.Sections.Count == 1);
                Assert.True(document.Fields.Count == 0);
                Assert.True(document.Hyperlinks.Count == 0);
                Assert.True(document.ParagraphsHyperlinks.Count == 0);
                Assert.True(document.Bookmarks.Count == 0);

                document.AddParagraph("Test 1");

                var hyperlink = document.AddParagraph("Hello users! Please visit ").AddBookmarkLink("bookmark below", "TestBookmark", new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "This is link to bookmark below shown within Tooltip" }).Paragraph;
                var hyperlinkElement = hyperlink.Hyperlink;
                Assert.NotNull(hyperlinkElement);

                Assert.True(hyperlink.UnderlineStyle == OfficeTextDecorationStyle.Single);
                Assert.True(hyperlink.Bold == false);
                Assert.True(hyperlink.Italic == false);
                Assert.Equal(Color.Hyperlink, hyperlink.Color);

                hyperlink.Bold = true;
                hyperlink.Italic = true;

                Assert.True(hyperlink.Bold);
                Assert.True(hyperlink.Italic);
                Assert.True(hyperlink.UnderlineStyle == OfficeTextDecorationStyle.Single);
                Assert.Equal(Color.Hyperlink, hyperlink.Color);

                hyperlink.Color = Color.Red;
                hyperlink.UnderlineStyle = OfficeTextDecorationStyle.Dashed;

                Assert.True(hyperlink.Color == Color.Red);
                Assert.True(hyperlink.UnderlineStyle == OfficeTextDecorationStyle.Dashed);

                Assert.True(hyperlinkElement!.Text == "bookmark below");

                Assert.True(document.Paragraphs.Count == 3);
                Assert.True(document.Hyperlinks.Count == 1);
                Assert.True(document.ParagraphsHyperlinks.Count == 1);

                document.AddParagraph("Test HYPERLINK ").AddHyperlink(" to website?", new Uri("https://evotec.xyz"));

                Assert.True(document.Paragraphs.Count == 5);
                Assert.True(document.Hyperlinks.Count == 2);
                Assert.True(document.ParagraphsHyperlinks.Count == 2);

                var hyperlink1 = document.AddParagraph("Test Email Address ").AddHyperlink("Przemysław Klys", new Uri("mailto:kontakt@evotec.pl?subject=Test Subject")).Paragraph;
                var hyperlink1Element = hyperlink1.Hyperlink;
                Assert.NotNull(hyperlink1Element);

                Assert.True(hyperlink1Element!.EmailAddress == "kontakt@evotec.pl");


                Assert.True(document.Paragraphs.Count == 7);
                Assert.True(document.Hyperlinks.Count == 3);
                Assert.True(document.ParagraphsHyperlinks.Count == 3);

                document.AddPageBreak();
                document.AddPageBreak();

                document.AddParagraph("Test HYPERLINK ").AddHyperlink(" to website?", new Uri("https://evotec.xyz"));
                document.AddParagraph("Test HYPERLINK ").AddHyperlink(" to website?", new Uri("https://evotec.pl"));

                Assert.True(document.Paragraphs.Count == 13);
                Assert.True(document.Hyperlinks.Count == 5);
                Assert.True(document.ParagraphsHyperlinks.Count == 5);

                document.Hyperlinks.Last().Remove();

                Assert.True(document.Paragraphs.Count == 12);
                Assert.True(document.Hyperlinks.Count == 4);
                Assert.True(document.ParagraphsHyperlinks.Count == 4);

                document.AddParagraph("Test 2").AddBookmark("TestBookmark");

                Assert.True(document.Paragraphs.Count == 14);
                Assert.True(document.Hyperlinks.Count == 4);
                Assert.True(document.ParagraphsHyperlinks.Count == 4);
                Assert.True(document.Bookmarks.Count == 1);

                Assert.True(document.Sections[0].Paragraphs.Count == 14);
                Assert.True(document.Sections[0].Hyperlinks.Count == 4);
                Assert.True(document.Sections[0].ParagraphsHyperlinks.Count == 4);
                Assert.True(document.Sections[0].Bookmarks.Count == 1);

                document.Save();

                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "HyperlinksTests.docx"))) {
                Assert.True(document.Paragraphs.Count == 14);
                Assert.True(document.Hyperlinks.Count == 4);
                Assert.True(document.ParagraphsHyperlinks.Count == 4);
                Assert.True(document.Bookmarks.Count == 1);
                Assert.True(document.Sections[0].Paragraphs.Count == 14);
                Assert.True(document.Sections[0].Hyperlinks.Count == 4);
                Assert.True(document.Sections[0].ParagraphsHyperlinks.Count == 4);
                Assert.True(document.Sections[0].Bookmarks.Count == 1);

                var secondHyperlink = document.Hyperlinks[1];
                Assert.NotNull(secondHyperlink);
                secondHyperlink.Uri = new Uri("https://evotec.pl");

                Assert.True(secondHyperlink.Uri == new Uri("https://evotec.pl"));

                Assert.True(secondHyperlink.Text == " to website?");

                var section = document.AddSection(WordSectionBreakType.NextPage);
                section.AddHyperlink("This is my website", new Uri("https://evotec.xyz"));
                section.AddHyperlink("This is second website", new Uri("https://evotec.pl"), new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "This is tooltip for my website 1" });
                document.AddHyperlink("This is third website", new Uri("https://evotec.se"), new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "This is tooltip for my website 2" });

                Assert.True(document.Paragraphs.Count == 17);

                var secLink0 = section.Hyperlinks[0];
                var secLink1 = section.Hyperlinks[1];
                var secLink2 = section.Hyperlinks[2];
                Assert.True(secLink0.Text == "This is my website");
                Assert.True(secLink1.Text == "This is second website");
                Assert.True(secLink2.Text == "This is third website");
                Assert.True(secLink0.Anchor == null);
                Assert.True(secLink1.Anchor == null);
                Assert.True(secLink2.Anchor == null);
                Assert.True(secLink0.Uri == new Uri("https://evotec.xyz"));
                Assert.True(secLink1.Uri == new Uri("https://evotec.pl"));
                Assert.True(secLink2.Uri == new Uri("https://evotec.se"));
                Assert.True(secLink0.Tooltip == null);
                Assert.True(secLink1.Tooltip == "This is tooltip for my website 1");
                Assert.True(secLink2.Tooltip == "This is tooltip for my website 2");

                var sec1 = document.Sections[1];
                var sec1Link0 = sec1.Hyperlinks[0];
                var sec1Link1 = sec1.Hyperlinks[1];
                var sec1Link2 = sec1.Hyperlinks[2];
                Assert.True(sec1Link0.Text == "This is my website");
                Assert.True(sec1Link1.Text == "This is second website");
                Assert.True(sec1Link2.Text == "This is third website");
                Assert.True(sec1Link0.Anchor == null);
                Assert.True(sec1Link1.Anchor == null);
                Assert.True(sec1Link2.Anchor == null);
                Assert.True(sec1Link0.Uri == new Uri("https://evotec.xyz"));
                Assert.True(sec1Link1.Uri == new Uri("https://evotec.pl"));
                Assert.True(sec1Link2.Uri == new Uri("https://evotec.se"));
                Assert.True(sec1Link0.Tooltip == null);
                Assert.True(sec1Link1.Tooltip == "This is tooltip for my website 1");
                Assert.True(sec1Link2.Tooltip == "This is tooltip for my website 2");

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "HyperlinksTests.docx"))) {
                Assert.True(document.Paragraphs.Count == 17);
                Assert.True(document.Hyperlinks.Count == 7);
                Assert.True(document.ParagraphsHyperlinks.Count == 7);
                Assert.True(document.Bookmarks.Count == 1);
                Assert.True(document.Sections[0].Paragraphs.Count == 14);
                Assert.True(document.Sections[0].Hyperlinks.Count == 4);
                Assert.True(document.Sections[0].ParagraphsHyperlinks.Count == 4);
                Assert.True(document.Sections[0].Bookmarks.Count == 1);

                var section1 = document.Sections[1];
                var sectionLink0 = section1.Hyperlinks[0];
                var sectionLink1 = section1.Hyperlinks[1];
                var sectionLink2 = section1.Hyperlinks[2];

                Assert.True(sectionLink0.Text == "This is my website");
                Assert.True(sectionLink1.Text == "This is second website");
                Assert.True(sectionLink2.Text == "This is third website");
                Assert.True(sectionLink0.Anchor == null);
                Assert.True(sectionLink1.Anchor == null);
                Assert.True(sectionLink2.Anchor == null);
                Assert.True(sectionLink0.Uri == new Uri("https://evotec.xyz"));
                Assert.True(sectionLink1.Uri == new Uri("https://evotec.pl"));
                Assert.True(sectionLink2.Uri == new Uri("https://evotec.se"));
                Assert.True(sectionLink0.Tooltip == null);
                Assert.True(sectionLink1.Tooltip == "This is tooltip for my website 1");
                Assert.True(sectionLink2.Tooltip == "This is tooltip for my website 2");

                sectionLink1.History = false;

                Assert.True(sectionLink2.Uri == new Uri("https://evotec.se"));
                Assert.True(sectionLink0.Tooltip == null);
                Assert.True(sectionLink1.Tooltip == "This is tooltip for my website 1");
                Assert.True(sectionLink2.Tooltip == "This is tooltip for my website 2");

                Assert.True(sectionLink0.IsEmail == false);
                Assert.True(sectionLink0.IsHttp == true);
                Assert.True(sectionLink0.Scheme == Uri.UriSchemeHttps);
                Assert.True(sectionLink0.History == true);
                Assert.True(sectionLink0.TargetFrame == null);


                Assert.True(sectionLink1.History == false);

                document.Save();
            }
        }

        [Fact]
        public void Test_CreatingWordWithHyperlinksVerification() {
            using (WordDocument document =
                   WordDocument.Create(Path.Combine(_directoryWithFiles, "HyperlinksTests.docx"))) {
                Assert.True(document.Paragraphs.Count == 0);
                Assert.True(document.Sections.Count == 1);
                Assert.True(document.Fields.Count == 0);
                Assert.True(document.Hyperlinks.Count == 0);
                Assert.True(document.ParagraphsHyperlinks.Count == 0);
                Assert.True(document.Bookmarks.Count == 0);

                var paragraph = document.AddParagraph("Test 1");
                Assert.True(paragraph.Bold == false);

                var hyperlink = document.AddParagraph("Hello users! Please visit ").AddBookmarkLink("bookmark below",
                    "TestBookmark", new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "This is link to bookmark below shown within Tooltip" }).Paragraph;
                var hyperlinkElement = hyperlink.Hyperlink;
                Assert.NotNull(hyperlinkElement);

                Assert.Null(ReadHyperlinkProperties(hyperlinkElement!)?.Bold);

                Assert.True(hyperlink.UnderlineStyle == OfficeTextDecorationStyle.Single);
                Assert.True(hyperlink.Bold == false);
                Assert.True(hyperlink.Italic == false);
                Assert.Equal(Color.Hyperlink, hyperlink.Color);

                hyperlink.Bold = true;
                hyperlink.Italic = true;

                Assert.True(hyperlink.Bold);
                Assert.True(hyperlink.Italic);
                Assert.True(hyperlink.UnderlineStyle == OfficeTextDecorationStyle.Single);
                Assert.Equal(Color.Hyperlink, hyperlink.Color);

                hyperlink.Color = Color.Red;
                hyperlink.UnderlineStyle = OfficeTextDecorationStyle.Dashed;


                var hyperlinkWithoutStyle = document.AddParagraph("Hello users! Please visit ").AddBookmarkLink("bookmark below",
                    "TestBookmark", new WordHyperlinkOptions { ApplyStyle = false, Tooltip = "This is link to bookmark below shown within Tooltip" }).Paragraph;
                var hyperlinkWithoutStyleElement = hyperlinkWithoutStyle.Hyperlink;
                Assert.NotNull(hyperlinkWithoutStyleElement);

                Assert.Null(ReadHyperlinkProperties(hyperlinkWithoutStyleElement!));

                hyperlinkWithoutStyle.Bold = true;
                Assert.True(hyperlinkWithoutStyle.Bold == true);
                RunProperties boldOnly = Assert.IsType<RunProperties>(ReadHyperlinkProperties(hyperlinkWithoutStyleElement));
                Assert.NotNull(boldOnly.Bold);

                Assert.True(boldOnly.Italic == null);
                Assert.True(boldOnly.Underline == null);
                Assert.True(boldOnly.Color == null);
                Assert.True(boldOnly.Spacing == null);
                Assert.True(boldOnly.FontSize == null);
                Assert.True(boldOnly.RunFonts == null);
                Assert.True(boldOnly.Highlight == null);
                Assert.True(boldOnly.Strike == null);
                Assert.True(boldOnly.DoubleStrike == null);
                Assert.True(boldOnly.Caps == null);

                hyperlinkWithoutStyle.Bold = true;
                hyperlinkWithoutStyle.Italic = true;
                hyperlinkWithoutStyle.Color = Color.Red;
                hyperlinkWithoutStyle.UnderlineStyle = OfficeTextDecorationStyle.Dashed;
                hyperlinkWithoutStyle.CharacterSpacing = OfficeLength.Emus((long)(2) * 635);
                hyperlinkWithoutStyle.FontSize = global::OfficeIMO.OfficeLength.Points(12);
                hyperlinkWithoutStyle.FontFamily = "Arial";
                hyperlinkWithoutStyle.Highlight = WordHighlightColor.Cyan;
                hyperlinkWithoutStyle.Strikethrough = true;
                hyperlinkWithoutStyle.StrikethroughStyle = OfficeTextDecorationStyle.Double;
                hyperlinkWithoutStyle.CapsStyle = WordCapsStyle.SmallCaps;

                Assert.True(hyperlinkWithoutStyle.Bold);
                Assert.True(hyperlinkWithoutStyle.Italic);
                Assert.True(hyperlinkWithoutStyle.UnderlineStyle == OfficeTextDecorationStyle.Dashed);
                Assert.True(hyperlinkWithoutStyle.Color == Color.Red);
                Assert.True(hyperlinkWithoutStyle.CharacterSpacing == OfficeLength.Emus(2 * 635));
                Assert.True(hyperlinkWithoutStyle.FontSize?.ToPoints() == 12);
                Assert.True(hyperlinkWithoutStyle.FontFamily == "Arial");
                Assert.True(hyperlinkWithoutStyle.Highlight == WordHighlightColor.Cyan);
                Assert.True(hyperlinkWithoutStyle.Strikethrough);
                Assert.Equal(OfficeTextDecorationStyle.Double, hyperlinkWithoutStyle.StrikethroughStyle);
                Assert.True(hyperlinkWithoutStyle.CapsStyle == WordCapsStyle.SmallCaps);

                RunProperties formatting = Assert.IsType<RunProperties>(ReadHyperlinkProperties(hyperlinkWithoutStyleElement));
                Assert.True(formatting.Bold != null);
                Assert.True(formatting.Italic != null);
                Assert.True(formatting.Underline != null);
                Assert.True(formatting.Color != null);
                Assert.True(formatting.Spacing != null);
                Assert.True(formatting.FontSize != null);
                Assert.True(formatting.RunFonts != null);
                Assert.True(formatting.Highlight != null);
                Assert.Null(formatting.Strike);
                Assert.True(formatting.DoubleStrike != null);
                Assert.True(formatting.Caps == null);
                Assert.True(formatting.SmallCaps != null);

                hyperlinkWithoutStyle.CapsStyle = WordCapsStyle.Caps;

                RunProperties caps = Assert.IsType<RunProperties>(ReadHyperlinkProperties(hyperlinkWithoutStyleElement));
                Assert.NotNull(caps.Caps);
                Assert.Null(caps.SmallCaps);

                Assert.True(hyperlinkWithoutStyle.CapsStyle == WordCapsStyle.Caps);

            }
        }

        [Fact]
        public void Test_CreatingWordWithHyperlinksInTables() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "HyperlinksTestsInTables.docx"))) {
                Assert.True(document.Paragraphs.Count == 0);
                Assert.True(document.Sections.Count == 1);
                Assert.True(document.Fields.Count == 0);
                Assert.True(document.Hyperlinks.Count == 0);
                Assert.True(document.ParagraphsHyperlinks.Count == 0);
                Assert.True(document.Bookmarks.Count == 0);

                document.AddParagraph("Test 1");

                document.AddTable(3, 3);

                document.Tables[0].Rows[0].Cells[0].Paragraphs[0].AddHyperlink(" to website?", new Uri("https://evotec.xyz"), new WordHyperlinkOptions { ApplyStyle = true });

                var tableParagraph = document.Tables[0].Rows[0].Cells[0].Paragraphs[1];
                Assert.True(tableParagraph.IsHyperlink == true);
                var tableHyperlink = tableParagraph.Hyperlink;
                Assert.NotNull(tableHyperlink);
                Assert.True(tableHyperlink!.IsHttp == true);
                Assert.True(tableHyperlink.Text == " to website?");

                Assert.True(document.Hyperlinks.Count == 1);

                var firstHyperlink = document.Hyperlinks[0];
                Assert.True(firstHyperlink.Text == " to website?");

                document.Save();
            }
        }

        [Fact]
        public void Test_RemoveHyperlinkMethod() {
            string filePath = Path.Combine(_directoryWithFiles, "HyperlinkRemove.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Text before ");
                paragraph.AddHyperlink("link", new Uri("https://evotec.xyz"));
                paragraph.AddText(" after");

                Assert.Single(document.Hyperlinks);
                Assert.Single(WordPackageView.For(document).Main!.Relationships,
                    relationship => relationship.Type == WordPackageView.HyperlinkRelationshipType);

                paragraph.RemoveHyperlink();

                Assert.Empty(document.Hyperlinks);
                Assert.DoesNotContain(WordPackageView.For(document).Main!.Relationships,
                    relationship => relationship.Type == WordPackageView.HyperlinkRelationshipType);
                Assert.Equal(2, paragraph.ParagraphNode.WElements("r").Count());

                // No disk roundtrip: validate in-memory state
            }
        }

        [Fact]
        public void Test_CreateFormattedHyperlink() {
            string filePath = Path.Combine(_directoryWithFiles, "FormattedHyperlink.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Link to ");
                paragraph.AddHyperlink("Google", new Uri("https://google.com"), new WordHyperlinkOptions { ApplyStyle = true });

                var reference = paragraph.Hyperlink;
                Assert.NotNull(reference);
                Assert.NotNull(ReadHyperlinkProperties(reference!));
                Assert.NotNull(ReadHyperlinkProperties(reference)!.Color);
                Assert.NotNull(ReadHyperlinkProperties(reference)!.Underline);
                Assert.NotNull(ReadHyperlinkProperties(reference)!.RunStyle);

                var created = reference.InsertFormattedHyperlinkAfter("Bing", new Uri("https://bing.com"));

                Assert.Equal("Bing", created.Text);
                Assert.Equal(new Uri("https://bing.com"), created.Uri);
                Assert.NotNull(ReadHyperlinkProperties(created));
                Assert.NotNull(ReadHyperlinkProperties(created)!.Color);
                Assert.NotNull(ReadHyperlinkProperties(created)!.Underline);
                Assert.NotNull(ReadHyperlinkProperties(created)!.RunStyle);
                Assert.Equal(ReadHyperlinkProperties(reference)!.Color!.Val, ReadHyperlinkProperties(created)!.Color!.Val);
                Assert.Equal(ReadHyperlinkProperties(reference)!.Color.ThemeColor, ReadHyperlinkProperties(created)!.Color.ThemeColor);
                Assert.Equal(ReadHyperlinkProperties(reference)!.Underline!.Val, ReadHyperlinkProperties(created)!.Underline!.Val);
                Assert.Equal(ReadHyperlinkProperties(reference)!.RunStyle!.Val, ReadHyperlinkProperties(created)!.RunStyle!.Val);
                Assert.Equal(2, paragraph.Xml().Elements<Hyperlink>().Count());

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(2, document.Paragraphs[0].Xml().Elements<Hyperlink>().Count());
                var secondLink = document.Paragraphs[0].Xml().Elements<Hyperlink>().ElementAt(1);
                Assert.Equal("Bing", secondLink.InnerText);
                document.Save();
            }
        }

        [Fact]
        public void Test_DuplicateHyperlink() {
            string filePath = Path.Combine(_directoryWithFiles, "DuplicateHyperlink.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Search using ");
                paragraph.AddHyperlink("Google", new Uri("https://google.com"), new WordHyperlinkOptions { ApplyStyle = true });
                var reference = paragraph.Hyperlink;
                Assert.NotNull(reference);

                var duplicate = WordHyperlink.DuplicateHyperlink(reference!);

                Assert.Equal(reference.Text, duplicate.Text);
                Assert.Equal(reference.Uri, duplicate.Uri);
                Assert.Equal(2, paragraph.Xml().Elements<Hyperlink>().Count());

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var links = document.Hyperlinks;
                Assert.Equal(2, links.Count);
                links[1].Remove(includingParagraph: false);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var link = Assert.Single(document.Hyperlinks);
                Assert.Equal(new Uri("https://google.com"), link.Uri);
                Assert.Equal("Google", link.Text);
            }
        }

        [Fact]
        public void Test_InsertFormattedHyperlinkBefore() {
            string filePath = Path.Combine(_directoryWithFiles, "FormattedBefore.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Link to ");
                paragraph.AddHyperlink("Google", new Uri("https://google.com"), new WordHyperlinkOptions { ApplyStyle = true });

                var reference = paragraph.Hyperlink;
                Assert.NotNull(reference);
                var created = reference!.InsertFormattedHyperlinkBefore("Bing", new Uri("https://bing.com"));

                Assert.Equal(2, paragraph.Xml().Elements<Hyperlink>().Count());
                Assert.Equal("Bing", paragraph.Xml().Elements<Hyperlink>().First().InnerText);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var firstLink = document.Paragraphs[0].Xml().Elements<Hyperlink>().First();
                Assert.Equal("Bing", firstLink.InnerText);
                document.Save();
            }
        }

        [Fact]
        public void Test_InsertFormattedHyperlinkInHeaderAndFooter() {
            string filePath = Path.Combine(_directoryWithFiles, "FormattedHeaderFooter.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                var paraHeader = header.AddParagraph("Search using ");
                paraHeader.AddHyperlink("Google", new Uri("https://google.com"), new WordHyperlinkOptions { ApplyStyle = true });
                var refHeader = paraHeader.Hyperlink;
                Assert.NotNull(refHeader);
                refHeader!.InsertFormattedHyperlinkAfter("Bing", new Uri("https://bing.com"));

                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var paraFooter = footer.AddParagraph("Find us on ");
                paraFooter.AddHyperlink("Yahoo", new Uri("https://yahoo.com"), new WordHyperlinkOptions { ApplyStyle = true });
                var refFooter = paraFooter.Hyperlink;
                Assert.NotNull(refFooter);
                refFooter!.InsertFormattedHyperlinkAfter("DuckDuckGo", new Uri("https://duckduckgo.com"));

                Assert.Equal(2, paraHeader.Xml().Elements<Hyperlink>().Count());
                Assert.Equal(2, paraFooter.Xml().Elements<Hyperlink>().Count());

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                var headerPara = header.Paragraphs[0];
                Assert.Equal(2, headerPara.Xml().Elements<Hyperlink>().Count());
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var footerPara = footer.Paragraphs[0];
                Assert.Equal(2, footerPara.Xml().Elements<Hyperlink>().Count());
                document.Save();
            }
        }

        [Fact]
        public void Test_CopyFormattingFromHyperlink() {
            string filePath = Path.Combine(_directoryWithFiles, "CopyFormatting.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Go to ");
                var refPara = paragraph.AddHyperlink("Google", new Uri("https://google.com"), new WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                refPara.Bold = true;
                var reference = refPara.Hyperlink;
                Assert.NotNull(reference);
                Assert.NotNull(ReadHyperlinkProperties(reference!));
                Assert.NotNull(ReadHyperlinkProperties(reference)!.Color);
                Assert.NotNull(ReadHyperlinkProperties(reference)!.Underline);

                paragraph.AddHyperlink("Bing", new Uri("https://bing.com"));
                var target = paragraph.Hyperlink;
                Assert.NotNull(target);
                target!.CopyFormattingFrom(reference);

                Assert.NotNull(ReadHyperlinkProperties(target));
                Assert.NotNull(ReadHyperlinkProperties(target)!.Color);
                Assert.NotNull(ReadHyperlinkProperties(target)!.Underline);
                Assert.Equal(ReadHyperlinkProperties(reference)!.Color!.Val, ReadHyperlinkProperties(target)!.Color!.Val);
                Assert.Equal(ReadHyperlinkProperties(reference)!.Underline!.Val, ReadHyperlinkProperties(target)!.Underline!.Val);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(2, document.Paragraphs[0].Xml().Elements<Hyperlink>().Count());
                document.Save();
            }
        }

        [Fact]
        public void Test_ListHyperlinkFormattingReuse() {
            string filePath = Path.Combine(_directoryWithFiles, "ListFormatting.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var first = document.AddList(WordListStyle.Bulleted);
                var google = first.AddItem("").AddHyperlink("Google", new Uri("https://google.com"), new WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                google.Bold = true;
                var googleRef = google.Hyperlink;
                Assert.NotNull(googleRef);

                var bing = first.AddItem("").AddHyperlink("Bing", new Uri("https://bing.com"), new WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                bing.Italic = true;
                var bingRef = bing.Hyperlink;
                Assert.NotNull(bingRef);

                document.AddParagraph("separator");

                var second = document.AddList(WordListStyle.Bulleted);
                var duck = second.AddItem("").AddHyperlink("DuckDuckGo", new Uri("https://duckduckgo.com")).Paragraph;
                var duckLink = duck.Hyperlink;
                Assert.NotNull(duckLink);
                duckLink!.CopyFormattingFrom(googleRef!);
                var start = second.AddItem("").AddHyperlink("Startpage", new Uri("https://startpage.com")).Paragraph;
                var startLink = start.Hyperlink;
                Assert.NotNull(startLink);
                startLink!.CopyFormattingFrom(bingRef!);

                Assert.True(duck.Bold);
                Assert.True(start.Italic);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(2, document.Lists.Count);
                document.Save();
            }
        }

    }
}
