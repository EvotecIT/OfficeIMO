using AngleSharp.Dom;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;
using M = DocumentFormat.OpenXml.Math;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void Test_WordToHtml_ContentControlWithSeveralRuns_ExportsTheWholeValue() {
            using var document = WordDocument.Create();
            document.AddParagraph("Status: ").Edit(paragraph => paragraph.Append(InlineControl("Status",
                TextRun("Value C ("),
                TextRun("draft", bold: true),
                TextRun(")"))));

            IElement input = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("input"));

            Assert.Equal("Value C (draft)", input.GetAttribute("value"));
        }

        [Fact]
        public void Test_WordToHtml_ContentControlWithALineBreak_ExportsATextArea() {
            using var document = WordDocument.Create();
            document.AddParagraph("Notes: ").Edit(paragraph => paragraph.Append(InlineControl("Notes",
                new Run(new Text("Line one"), new Break(), new Text("Line two")))));

            IElement textArea = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("textarea"));

            Assert.Equal("Line one\nLine two", textArea.TextContent);
        }

        [Fact]
        public void Test_WordToHtml_ContentControlInsideAContentControl_ExportsTheInnerValue() {
            using var document = WordDocument.Create();
            document.AddParagraph().Edit(paragraph => paragraph.Append(InlineControl("Division",
                TextRun("Division: "),
                InlineControl("Group", TextRun("Group A")))));

            IElement input = Assert.Single(ParseBody(document.ToHtml()).QuerySelectorAll("input"));

            Assert.Equal("Division: Group A", input.GetAttribute("value"));
        }

        [Fact]
        public void Test_WordToHtml_HeaderAndFooterParagraphsWithSeveralRuns_AreExportedOnce() {
            using var document = WordDocument.Create();
            document.AddParagraph("Body");
            WordPageSetup pageSetup = document.Sections[0].PageSetup;
            pageSetup.Header.AddParagraph().Edit(paragraph => paragraph.Append(
                InlineControl("Label", TextRun("Reference Number:")),
                InlineControl("Value", TextRun("1234"))));
            pageSetup.Footer.AddParagraph().Edit(paragraph => paragraph.Append(
                TextRun("Page "),
                TextRun("footer", bold: true)));

            IElement body = ParseBody(document.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true }));

            IElement header = Assert.Single(body.QuerySelectorAll("header"));
            Assert.Single(header.QuerySelectorAll("p"));
            Assert.Equal(2, header.QuerySelectorAll("input").Length);
            IElement footer = Assert.Single(body.QuerySelectorAll("footer"));
            Assert.Equal("Page footer", Assert.Single(footer.QuerySelectorAll("p")).TextContent);
        }

        [Fact]
        public void Test_WordToHtml_VisibleContentPolicy_ExportsContentControlsAsFormattedText() {
            using var document = WordDocument.Create();
            document.AddParagraph("Status: ").Edit(paragraph => paragraph.Append(
                InlineControl("Status",
                    TextRun("Value C ("),
                    TextRun("draft", bold: true),
                    TextRun(")")),
                TextRun(" / "),
                InlineControl("Division",
                    TextRun("Division: "),
                    InlineControl("Group", TextRun("Group A")))));

            IElement body = ParseBody(document.ToHtml(new WordHtmlExportOptions {
                ContentControlPolicy = WordContentControlExportPolicy.VisibleContent
            }));

            Assert.Empty(body.QuerySelectorAll("input, select, textarea, datalist"));
            IElement paragraph = Assert.Single(body.QuerySelectorAll("p"));
            Assert.Equal("Status: Value C (draft) / Division: Group A", paragraph.TextContent);
            Assert.Equal("draft", Assert.Single(paragraph.QuerySelectorAll("strong, b")).TextContent);
        }

        [Fact]
        public void Test_WordToHtml_VisibleContentPolicy_ExportsListAndDateControlsAsTheirText() {
            using var document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Priority: ");
            WordDropDownList priority = paragraph.AddDropDownList(new[] { "Low", "Medium", "High" }, "Priority", "priority");
            priority.SelectedValue = "High";
            paragraph.AddText(" Due: ");
            // As Word saves a picked date: the control's content holds the date in the control's own format.
            paragraph.Edit(xml => xml.Append(new SdtRun(
                new SdtProperties(
                    new SdtAlias { Val = "Due" },
                    new SdtContentDate(new DateFormat { Val = "d MMMM yyyy" }) { FullDate = new DateTime(2026, 12, 14) }),
                new SdtContentRun(TextRun("14 December 2026")))));

            IElement body = ParseBody(document.ToHtml(new WordHtmlExportOptions {
                ContentControlPolicy = WordContentControlExportPolicy.VisibleContent
            }));

            Assert.Empty(body.QuerySelectorAll("input, select, textarea, datalist"));
            Assert.Equal("Priority: High Due: 14 December 2026", Assert.Single(body.QuerySelectorAll("p")).TextContent);
        }

        [Fact]
        public void Test_WordToHtml_VisibleContentPolicy_ExportsAListControlBesideAnEquationAsText() {
            using var document = WordDocument.Create();
            document.AddParagraph().Edit(paragraph => paragraph.Append(InlineControl("Formula",
                TextRun("x = "),
                new M.OfficeMath(new M.Run(new M.Text("y"))),
                new SdtRun(
                    new SdtProperties(new SdtContentDropDownList(new ListItem { DisplayText = "High", Value = "High" })),
                    new SdtContentRun(TextRun(" High"))))));

            string html = document.ToHtml(new WordHtmlExportOptions {
                ContentControlPolicy = WordContentControlExportPolicy.VisibleContent
            });

            IElement paragraph = Assert.Single(ParseBody(html).QuerySelectorAll("p"));
            Assert.Empty(paragraph.QuerySelectorAll("input, select, textarea, datalist"));
            Assert.Single(paragraph.QuerySelectorAll("math"));
            Assert.StartsWith("x = ", paragraph.TextContent, StringComparison.Ordinal);
            Assert.EndsWith(" High", paragraph.TextContent, StringComparison.Ordinal);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void Test_WordToHtml_RunWithTextAroundLineBreaks_KeepsTheBreaksInPlace(bool inContentControl, bool bold) {
            using var document = WordDocument.Create();
            var run = new Run(new Text("Line one"), new Break(), new Text("Line two"), new Break(), new Text("Line three"));
            if (bold) run.PrependChild(new RunProperties(new Bold()));
            document.AddParagraph("Notes: ").Edit(paragraph => paragraph.Append(inContentControl ? InlineControl("Notes", run) : run));

            IElement paragraph = Assert.Single(ParseBody(document.ToHtml(new WordHtmlExportOptions {
                ContentControlPolicy = WordContentControlExportPolicy.VisibleContent
            })).QuerySelectorAll("p"));

            const string lines = "Line one<br>Line two<br>Line three";
            Assert.Equal("Notes: " + (bold ? "<strong>" + lines + "</strong>" : lines), paragraph.InnerHtml);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_WordToHtml_RunWithAPictureBesideText_KeepsBothInOrder(bool inContentControl) {
            using var document = WordDocument.Create();
            string imagePath = Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png");
            WordParagraph picture = document.AddParagraph();
            picture.AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            picture.Edit(paragraph => {
                Run run = paragraph.Descendants<Run>().Single(item => item.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                var drawing = run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Single();
                drawing.InsertBeforeSelf(new Text("before ") { Space = SpaceProcessingModeValues.Preserve });
                drawing.InsertAfterSelf(new Text(" after") { Space = SpaceProcessingModeValues.Preserve });
                if (!inContentControl) return;
                var control = new SdtRun(new SdtProperties(new SdtAlias { Val = "Figure" }), new SdtContentRun());
                run.InsertBeforeSelf(control);
                run.Remove();
                control.SdtContentRun!.Append(run);
            });

            IElement exported = Assert.Single(ParseBody(document.ToHtml(new WordHtmlExportOptions {
                ContentControlPolicy = WordContentControlExportPolicy.VisibleContent
            })).QuerySelectorAll("p"));

            Assert.Equal("before  after", exported.TextContent);
            IElement image = Assert.Single(exported.QuerySelectorAll("img"));
            Assert.Equal("before ", image.PreviousSibling!.TextContent);
        }

        [Fact]
        public void Test_WordToHtml_RunWithAFootnoteReferenceBesideText_KeepsBoth() {
            using var document = WordDocument.Create();
            WordParagraph noted = document.AddParagraph("Intro");
            noted.AddFootNote("The note");
            noted.Edit(paragraph => paragraph.Descendants<FootnoteReference>().Single()
                .InsertBeforeSelf(new Text("claim") { Space = SpaceProcessingModeValues.Preserve }));

            IElement exported = ParseBody(document.ToHtml()).QuerySelectorAll("p").First(item => item.TextContent.StartsWith("Intro", StringComparison.Ordinal));

            Assert.StartsWith("Introclaim", exported.TextContent, StringComparison.Ordinal);
            Assert.NotEmpty(exported.QuerySelectorAll("sup a, a sup"));
        }

        [Fact]
        public void Test_WordToHtml_HeaderParagraphWithStructuralBookmark_KeepsItsSection() {
            using var document = WordDocument.Create();
            document.AddParagraph("Body");
            document.Sections[0].PageSetup.Header.AddParagraph().Edit(paragraph => paragraph.Append(
                TextRun("Reference "),
                new BookmarkStart { Id = "7", Name = "section:target" },
                new BookmarkEnd { Id = "7" },
                InlineControl("Value", TextRun("1234"))));

            IElement header = Assert.Single(ParseBody(document.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true })).QuerySelectorAll("header"));

            Assert.Equal("target", Assert.Single(header.QuerySelectorAll("section")).Id);
            Assert.Single(header.QuerySelectorAll("p"));
        }

        [Fact]
        public void Test_WordToHtml_FormControlsPolicy_IsTheDefault() {
            Assert.Equal(WordContentControlExportPolicy.FormControls, new WordHtmlExportOptions().ContentControlPolicy);
        }

        static SdtRun InlineControl(string alias, params OpenXmlElement[] content) =>
            new(new SdtProperties(new SdtAlias { Val = alias }), new SdtContentRun(content));

        static Run TextRun(string text, bool bold = false) {
            var run = new Run();
            if (bold) {
                run.Append(new RunProperties(new Bold()));
            }

            run.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
            return run;
        }

        static IElement ParseBody(string html) => HtmlDocumentParser.ParseDocument(html).Body!;
    }
}
