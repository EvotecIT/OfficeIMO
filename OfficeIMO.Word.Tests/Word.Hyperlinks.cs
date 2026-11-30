using System.Text;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using SemanticComparison;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public partial class Word {

        private static Hyperlink ReadHyperlinkXml(WordHyperLink hyperlink) =>
            hyperlink.ElementNode.SdkElement as Hyperlink ?? new Hyperlink(Encoding.UTF8.GetString(hyperlink.ElementNode.OuterXml()));

        private static RunProperties? ReadHyperlinkProperties(WordHyperLink hyperlink) {
            var properties = hyperlink.PropertiesNode;
            return properties.IsNone ? null : properties.SdkElement as RunProperties ?? new RunProperties(Encoding.UTF8.GetString(properties.OuterXml()));
        }

        [Fact]
        public void Test_CreatingWordWithHyperlinks() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "HyperlinksTests.docx"))) {
                Assert.True(document.Paragraphs.Count == 0);
                Assert.True(document.Sections.Count == 1);
                Assert.True(document.Fields.Count == 0);
                Assert.True(document.HyperLinks.Count == 0);
                Assert.True(document.ParagraphsHyperLinks.Count == 0);
                Assert.True(document.Bookmarks.Count == 0);

                document.AddParagraph("Test 1");

                var hyperlink = document.AddParagraph("Hello users! Please visit ").AddHyperLink("bookmark below", "TestBookmark", true, "This is link to bookmark below shown within Tooltip").Paragraph;
                var hyperlinkElement = hyperlink.Hyperlink;
                Assert.NotNull(hyperlinkElement);

                Assert.True(hyperlink.Underline == WordUnderlineStyle.Single);
                Assert.True(hyperlink.Bold == false);
                Assert.True(hyperlink.Italic == false);
                Assert.True(hyperlink.Color == Color.Blue);

                hyperlink.Bold = true;
                hyperlink.Italic = true;

                Assert.True(hyperlink.Bold);
                Assert.True(hyperlink.Italic);
                Assert.True(hyperlink.Underline == WordUnderlineStyle.Single);
                Assert.True(hyperlink.Color == Color.Blue);

                hyperlink.Color = Color.Red;
                hyperlink.Underline = WordUnderlineStyle.Dash;

                Assert.True(hyperlink.Color == Color.Red);
                Assert.True(hyperlink.Underline == WordUnderlineStyle.Dash);

                Assert.True(hyperlinkElement!.Text == "bookmark below");

                Assert.True(document.Paragraphs.Count == 3);
                Assert.True(document.HyperLinks.Count == 1);
                Assert.True(document.ParagraphsHyperLinks.Count == 1);

                document.AddParagraph("Test HYPERLINK ").AddHyperLink(" to website?", new Uri("https://evotec.xyz"));

                Assert.True(document.Paragraphs.Count == 5);
                Assert.True(document.HyperLinks.Count == 2);
                Assert.True(document.ParagraphsHyperLinks.Count == 2);

                var hyperlink1 = document.AddParagraph("Test Email Address ").AddHyperLink("Przemysław Klys", new Uri("mailto:kontakt@evotec.pl?subject=Test Subject")).Paragraph;
                var hyperlink1Element = hyperlink1.Hyperlink;
                Assert.NotNull(hyperlink1Element);

                Assert.True(hyperlink1Element!.EmailAddress == "kontakt@evotec.pl");


                Assert.True(document.Paragraphs.Count == 7);
                Assert.True(document.HyperLinks.Count == 3);
                Assert.True(document.ParagraphsHyperLinks.Count == 3);

                document.AddPageBreak();
                document.AddPageBreak();

                document.AddParagraph("Test HYPERLINK ").AddHyperLink(" to website?", new Uri("https://evotec.xyz"));
                document.AddParagraph("Test HYPERLINK ").AddHyperLink(" to website?", new Uri("https://evotec.pl"));

                Assert.True(document.Paragraphs.Count == 13);
                Assert.True(document.HyperLinks.Count == 5);
                Assert.True(document.ParagraphsHyperLinks.Count == 5);

                document.HyperLinks.Last().Remove();

                Assert.True(document.Paragraphs.Count == 12);
                Assert.True(document.HyperLinks.Count == 4);
                Assert.True(document.ParagraphsHyperLinks.Count == 4);

                document.AddParagraph("Test 2").AddBookmark("TestBookmark");

                Assert.True(document.Paragraphs.Count == 14);
                Assert.True(document.HyperLinks.Count == 4);
                Assert.True(document.ParagraphsHyperLinks.Count == 4);
                Assert.True(document.Bookmarks.Count == 1);

                Assert.True(document.Sections[0].Paragraphs.Count == 14);
                Assert.True(document.Sections[0].HyperLinks.Count == 4);
                Assert.True(document.Sections[0].ParagraphsHyperLinks.Count == 4);
                Assert.True(document.Sections[0].Bookmarks.Count == 1);

                document.Save();

                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "HyperlinksTests.docx"))) {
                Assert.True(document.Paragraphs.Count == 14);
                Assert.True(document.HyperLinks.Count == 4);
                Assert.True(document.ParagraphsHyperLinks.Count == 4);
                Assert.True(document.Bookmarks.Count == 1);
                Assert.True(document.Sections[0].Paragraphs.Count == 14);
                Assert.True(document.Sections[0].HyperLinks.Count == 4);
                Assert.True(document.Sections[0].ParagraphsHyperLinks.Count == 4);
                Assert.True(document.Sections[0].Bookmarks.Count == 1);

                var secondHyperlink = document.HyperLinks[1];
                Assert.NotNull(secondHyperlink);
                secondHyperlink.Uri = new Uri("https://evotec.pl");

                Assert.True(secondHyperlink.Uri == new Uri("https://evotec.pl"));

                Assert.True(secondHyperlink.Text == " to website?");

                var section = document.AddSection(WordSectionBreakType.NextPage);
                section.AddHyperLink("This is my website", new Uri("https://evotec.xyz"));
                section.AddHyperLink("This is second website", new Uri("https://evotec.pl"), true, "This is tooltip for my website 1");
                document.AddHyperLink("This is third website", new Uri("https://evotec.se"), true, "This is tooltip for my website 2");

                Assert.True(document.Paragraphs.Count == 17);

                var secLink0 = section.HyperLinks[0];
                var secLink1 = section.HyperLinks[1];
                var secLink2 = section.HyperLinks[2];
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
                var sec1Link0 = sec1.HyperLinks[0];
                var sec1Link1 = sec1.HyperLinks[1];
                var sec1Link2 = sec1.HyperLinks[2];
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
                Assert.True(document.HyperLinks.Count == 7);
                Assert.True(document.ParagraphsHyperLinks.Count == 7);
                Assert.True(document.Bookmarks.Count == 1);
                Assert.True(document.Sections[0].Paragraphs.Count == 14);
                Assert.True(document.Sections[0].HyperLinks.Count == 4);
                Assert.True(document.Sections[0].ParagraphsHyperLinks.Count == 4);
                Assert.True(document.Sections[0].Bookmarks.Count == 1);

                var section1 = document.Sections[1];
                var sectionLink0 = section1.HyperLinks[0];
                var sectionLink1 = section1.HyperLinks[1];
                var sectionLink2 = section1.HyperLinks[2];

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
                Assert.True(document.HyperLinks.Count == 0);
                Assert.True(document.ParagraphsHyperLinks.Count == 0);
                Assert.True(document.Bookmarks.Count == 0);

                var paragraph = document.AddParagraph("Test 1");
                Assert.True(paragraph.Bold == false);

                var hyperlink = document.AddParagraph("Hello users! Please visit ").AddHyperLink("bookmark below",
                    "TestBookmark", true, "This is link to bookmark below shown within Tooltip").Paragraph;
                var hyperlinkElement = hyperlink.Hyperlink;
                Assert.NotNull(hyperlinkElement);

                Assert.True(hyperlinkElement!._runProperties?.Bold == null);

                Assert.True(hyperlink.Underline == WordUnderlineStyle.Single);
                Assert.True(hyperlink.Bold == false);
                Assert.True(hyperlink.Italic == false);
                Assert.True(hyperlink.Color == Color.Blue);

                hyperlink.Bold = true;
                hyperlink.Italic = true;

                Assert.True(hyperlink.Bold);
                Assert.True(hyperlink.Italic);
                Assert.True(hyperlink.Underline == WordUnderlineStyle.Single);
                Assert.True(hyperlink.Color == Color.Blue);

                hyperlink.Color = Color.Red;
                hyperlink.Underline = WordUnderlineStyle.Dash;


                var hyperlinkWithoutStyle = document.AddParagraph("Hello users! Please visit ").AddHyperLink("bookmark below",
                    "TestBookmark", false, "This is link to bookmark below shown within Tooltip").Paragraph;
                var hyperlinkWithoutStyleElement = hyperlinkWithoutStyle.Hyperlink;
                Assert.NotNull(hyperlinkWithoutStyleElement);

                Assert.True(hyperlinkWithoutStyleElement!._runProperties == null);

                hyperlinkWithoutStyle.Bold = true;
                Assert.True(hyperlinkWithoutStyle.Bold == true);
                Assert.True(hyperlinkWithoutStyleElement._runProperties!.Bold != null);

                Assert.True(hyperlinkWithoutStyleElement._runProperties.Italic == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Underline == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Color == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Spacing == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.FontSize == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.RunFonts == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Highlight == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Strike == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.DoubleStrike == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Caps == null);

                hyperlinkWithoutStyle.Bold = true;
                hyperlinkWithoutStyle.Italic = true;
                hyperlinkWithoutStyle.Color = Color.Red;
                hyperlinkWithoutStyle.Underline = WordUnderlineStyle.Dash;
                hyperlinkWithoutStyle.Spacing = OfficeLength.Emus((long)(2) * 635);
                hyperlinkWithoutStyle.FontSize = global::OfficeIMO.OfficeLength.Points(12);
                hyperlinkWithoutStyle.FontFamily = "Arial";
                hyperlinkWithoutStyle.Highlight = WordHighlightColor.Cyan;
                hyperlinkWithoutStyle.Strikethrough = true;
                hyperlinkWithoutStyle.DoubleStrikethrough = true;
                hyperlinkWithoutStyle.CapsStyle = WordCapsStyle.SmallCaps;

                Assert.True(hyperlinkWithoutStyle.Bold);
                Assert.True(hyperlinkWithoutStyle.Italic);
                Assert.True(hyperlinkWithoutStyle.Underline == WordUnderlineStyle.Dash);
                Assert.True(hyperlinkWithoutStyle.Color == Color.Red);
                Assert.True(hyperlinkWithoutStyle.Spacing == OfficeLength.Emus(2 * 635));
                Assert.True(hyperlinkWithoutStyle.FontSize?.ToPoints() == 12);
                Assert.True(hyperlinkWithoutStyle.FontFamily == "Arial");
                Assert.True(hyperlinkWithoutStyle.Highlight == WordHighlightColor.Cyan);
                Assert.True(hyperlinkWithoutStyle.Strikethrough);
                Assert.True(hyperlinkWithoutStyle.DoubleStrikethrough);
                Assert.True(hyperlinkWithoutStyle.CapsStyle == WordCapsStyle.SmallCaps);

                Assert.True(hyperlinkWithoutStyleElement._runProperties.Bold != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Italic != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Underline != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Color != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Spacing != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.FontSize != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.RunFonts != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Highlight != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Strike != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.DoubleStrike != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.Caps == null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.SmallCaps != null);

                hyperlinkWithoutStyle.CapsStyle = WordCapsStyle.Caps;

                Assert.True(hyperlinkWithoutStyleElement._runProperties.Caps != null);
                Assert.True(hyperlinkWithoutStyleElement._runProperties.SmallCaps == null);

                Assert.True(hyperlinkWithoutStyle.CapsStyle == WordCapsStyle.Caps);

            }
        }

        [Fact]
        public void Test_CreatingWordWithHyperlinksInTables() {
            using (WordDocument document = WordDocument.Create(Path.Combine(_directoryWithFiles, "HyperlinksTestsInTables.docx"))) {
                Assert.True(document.Paragraphs.Count == 0);
                Assert.True(document.Sections.Count == 1);
                Assert.True(document.Fields.Count == 0);
                Assert.True(document.HyperLinks.Count == 0);
                Assert.True(document.ParagraphsHyperLinks.Count == 0);
                Assert.True(document.Bookmarks.Count == 0);

                document.AddParagraph("Test 1");

                document.AddTable(3, 3);

                document.Tables[0].Rows[0].Cells[0].Paragraphs[0].AddHyperLink(" to website?", new Uri("https://evotec.xyz"), addStyle: true);

                var tableParagraph = document.Tables[0].Rows[0].Cells[0].Paragraphs[1];
                Assert.True(tableParagraph.IsHyperLink == true);
                var tableHyperlink = tableParagraph.Hyperlink;
                Assert.NotNull(tableHyperlink);
                Assert.True(tableHyperlink!.IsHttp == true);
                Assert.True(tableHyperlink.Text == " to website?");

                Assert.True(document.HyperLinks.Count == 1);

                var firstHyperlink = document.HyperLinks[0];
                Assert.True(firstHyperlink.Text == " to website?");

                document.Save();
            }
        }

        [Fact]
        public void Test_RemoveHyperLinkMethod() {
            string filePath = Path.Combine(_directoryWithFiles, "HyperlinkRemove.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Text before ");
                paragraph.AddHyperLink("link", new Uri("https://evotec.xyz"));
                paragraph.AddText(" after");

                Assert.Single(document.HyperLinks);
                Assert.Single(WordPackageView.For(document).Main!.Relationships,
                    relationship => relationship.Type == WordPackageView.HyperlinkRelationshipType);

                paragraph.RemoveHyperLink();

                Assert.Empty(document.HyperLinks);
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
                paragraph.AddHyperLink("Google", new Uri("https://google.com"), addStyle: true);

                var reference = paragraph.Hyperlink;
                Assert.NotNull(reference);
                Assert.NotNull(ReadHyperlinkProperties(reference!));
                Assert.NotNull(ReadHyperlinkProperties(reference)!.Color);
                Assert.NotNull(ReadHyperlinkProperties(reference)!.Underline);
                Assert.NotNull(ReadHyperlinkProperties(reference)!.RunStyle);

                var created = WordHyperLink.CreateFormattedHyperlink(reference, "Bing", new Uri("https://bing.com"));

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
                Assert.Equal(2, paragraph._paragraph.Elements<Hyperlink>().Count());

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(2, document.Paragraphs[0]._paragraph.Elements<Hyperlink>().Count());
                var secondLink = document.Paragraphs[0]._paragraph.Elements<Hyperlink>().ElementAt(1);
                Assert.Equal("Bing", secondLink.InnerText);
                document.Save();
            }
        }

        [Fact]
        public void Test_DuplicateHyperlink() {
            string filePath = Path.Combine(_directoryWithFiles, "DuplicateHyperlink.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Search using ");
                paragraph.AddHyperLink("Google", new Uri("https://google.com"), addStyle: true);
                var reference = paragraph.Hyperlink;
                Assert.NotNull(reference);

                var duplicate = WordHyperLink.DuplicateHyperlink(reference!);

                Assert.Equal(reference.Text, duplicate.Text);
                Assert.Equal(reference.Uri, duplicate.Uri);
                Assert.Equal(2, paragraph._paragraph.Elements<Hyperlink>().Count());

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var links = document.HyperLinks;
                Assert.Equal(2, links.Count);
                links[1].Remove(includingParagraph: false);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var link = Assert.Single(document.HyperLinks);
                Assert.Equal(new Uri("https://google.com"), link.Uri);
                Assert.Equal("Google", link.Text);
            }
        }

        [Fact]
        public void Test_InsertFormattedHyperlinkBefore() {
            string filePath = Path.Combine(_directoryWithFiles, "FormattedBefore.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Link to ");
                paragraph.AddHyperLink("Google", new Uri("https://google.com"), addStyle: true);

                var reference = paragraph.Hyperlink;
                Assert.NotNull(reference);
                var created = reference!.InsertFormattedHyperlinkBefore("Bing", new Uri("https://bing.com"));

                Assert.Equal(2, paragraph._paragraph.Elements<Hyperlink>().Count());
                Assert.Equal("Bing", paragraph._paragraph.Elements<Hyperlink>().First().InnerText);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var firstLink = document.Paragraphs[0]._paragraph.Elements<Hyperlink>().First();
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
                paraHeader.AddHyperLink("Google", new Uri("https://google.com"), addStyle: true);
                var refHeader = paraHeader.Hyperlink;
                Assert.NotNull(refHeader);
                refHeader!.InsertFormattedHyperlinkAfter("Bing", new Uri("https://bing.com"));

                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var paraFooter = footer.AddParagraph("Find us on ");
                paraFooter.AddHyperLink("Yahoo", new Uri("https://yahoo.com"), addStyle: true);
                var refFooter = paraFooter.Hyperlink;
                Assert.NotNull(refFooter);
                refFooter!.InsertFormattedHyperlinkAfter("DuckDuckGo", new Uri("https://duckduckgo.com"));

                Assert.Equal(2, paraHeader._paragraph.Elements<Hyperlink>().Count());
                Assert.Equal(2, paraFooter._paragraph.Elements<Hyperlink>().Count());

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                var header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                var headerPara = header.Paragraphs[0];
                Assert.Equal(2, headerPara._paragraph.Elements<Hyperlink>().Count());
                var footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                var footerPara = footer.Paragraphs[0];
                Assert.Equal(2, footerPara._paragraph.Elements<Hyperlink>().Count());
                document.Save();
            }
        }

        [Fact]
        public void Test_CopyFormattingFromHyperlink() {
            string filePath = Path.Combine(_directoryWithFiles, "CopyFormatting.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var paragraph = document.AddParagraph("Go to ");
                var refPara = paragraph.AddHyperLink("Google", new Uri("https://google.com"), addStyle: true).Paragraph;
                refPara.Bold = true;
                var reference = refPara.Hyperlink;
                Assert.NotNull(reference);
                Assert.NotNull(ReadHyperlinkProperties(reference!));
                Assert.NotNull(ReadHyperlinkProperties(reference)!.Color);
                Assert.NotNull(ReadHyperlinkProperties(reference)!.Underline);

                paragraph.AddHyperLink("Bing", new Uri("https://bing.com"));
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
                Assert.Equal(2, document.Paragraphs[0]._paragraph.Elements<Hyperlink>().Count());
                document.Save();
            }
        }

        [Fact]
        public void Test_ListHyperlinkFormattingReuse() {
            string filePath = Path.Combine(_directoryWithFiles, "ListFormatting.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var first = document.AddList(WordListStyle.Bulleted);
                var google = first.AddItem("").AddHyperLink("Google", new Uri("https://google.com"), addStyle: true).Paragraph;
                google.Bold = true;
                var googleRef = google.Hyperlink;
                Assert.NotNull(googleRef);

                var bing = first.AddItem("").AddHyperLink("Bing", new Uri("https://bing.com"), addStyle: true).Paragraph;
                bing.Italic = true;
                var bingRef = bing.Hyperlink;
                Assert.NotNull(bingRef);

                document.AddParagraph("separator");

                var second = document.AddList(WordListStyle.Bulleted);
                var duck = second.AddItem("").AddHyperLink("DuckDuckGo", new Uri("https://duckduckgo.com")).Paragraph;
                var duckLink = duck.Hyperlink;
                Assert.NotNull(duckLink);
                duckLink!.CopyFormattingFrom(googleRef!);
                var start = second.AddItem("").AddHyperLink("Startpage", new Uri("https://startpage.com")).Paragraph;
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
