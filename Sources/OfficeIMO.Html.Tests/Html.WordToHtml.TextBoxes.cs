using AngleSharp.Dom;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // A text box's text was merged into its anchor paragraph as plain text, losing its paragraphs, formatting and frame.
        [Fact]
        public void Test_WordToHtml_AnchoredTextBoxFloatsBeforeItsParagraphWithItsOwnContent() {
            using WordDocument document = WordDocument.Create();
            WordParagraph anchor = document.AddParagraph("Anchor text.");
            WordTextBox textBox = anchor.AddTextBox("Boxed", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
            textBox.HorizontalAlignment = WordHorizontalPlacement.Right;
            textBox.Paragraphs[0].Bold = true;

            IElement body = ParseBody(document.ToHtml());

            Assert.Equal(new[] { "div", "p" }, body.Children.Select(_ => _.LocalName).ToArray());
            IElement box = body.Children[0];
            Assert.Equal("officeimo-textbox", box.ClassName);
            Assert.Contains("float:right", box.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("Boxed", box.QuerySelector("p > strong")?.TextContent.Trim());
            Assert.Equal("Anchor text.", body.Children[1].TextContent);
        }

        [Fact]
        public void Test_WordToHtml_TextBoxFrameKeepsSizeFillOutlineInsetsAndAnchoring() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("Framed", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            textBox.Width = OfficeIMO.OfficeLength.Points(144);
            textBox.Height = OfficeIMO.OfficeLength.Points(72);
            textBox.FillColor = OfficeIMO.OfficeColor.Parse("#336699");
            var shapeProperties = textBox.ShapePropertiesNode;
            var outline = shapeProperties.Append(shapeProperties.CreateElement(WordXml.A, "ln"));
            outline.SetAttribute("w", "25400");
            outline.Append(outline.CreateElement(WordXml.A, "solidFill"))
                .Append(outline.CreateElement(WordXml.A, "srgbClr")).SetAttribute("val", "FF0000");
            var bodyProperties = textBox.BodyPropertiesNode;
            bodyProperties.SetAttribute("lIns", "0");
            bodyProperties.SetAttribute("tIns", "127000");
            bodyProperties.SetAttribute("anchor", "ctr");

            string? style = ParseBody(document.ToHtml()).QuerySelector("div.officeimo-textbox")?.GetAttribute("style");

            Assert.Equal(
                "box-sizing:border-box;width:144pt;min-height:72pt;background-color:#336699;border:2pt solid #ff0000;" +
                "padding:10pt 7.2pt 3.6pt 0pt;display:flex;flex-direction:column;justify-content:center",
                style);
        }

        [Fact]
        public void Test_WordToHtml_InlineTextBoxFollowsItsParagraphText() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Before ");
            paragraph.AddTextBox("Inline box", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });

            IElement body = ParseBody(document.ToHtml());

            Assert.Equal(new[] { "p", "div" }, body.Children.Select(_ => _.LocalName).ToArray());
            Assert.Equal("Before ", body.Children[0].TextContent);
            Assert.Equal("Inline box", body.Children[1].TextContent.Trim());
        }

        [Fact]
        public void Test_WordToHtml_ParagraphHoldingOnlyATextBoxLeavesNoEmptyParagraph() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddTextBox("Alone", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });

            IElement body = ParseBody(document.ToHtml());

            IElement box = Assert.Single(body.Children);
            Assert.Equal("div", box.LocalName);
        }

        [Fact]
        public void Test_WordToHtml_TextBoxInAListItemStaysInTheItemAndKeepsTheList() {
            using WordDocument document = WordDocument.Create();
            WordList list = document.AddList(WordListStyle.Numbered);
            list.AddItem("First");
            list.AddItem("Second").AddTextBox("Note", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
            list.AddItem("Third");

            IElement body = ParseBody(document.ToHtml());

            IElement orderedList = Assert.Single(body.Children);
            IElement[] items = orderedList.Children.ToArray();
            Assert.Equal(3, items.Length);
            Assert.Equal("Note", items[1].QuerySelector("div.officeimo-textbox")?.TextContent.Trim());
            Assert.Equal("Third", items[2].TextContent);
        }

        [Fact]
        public void Test_WordToHtml_VmlTextBoxWithItsFillTurnedOffHasNoBackground() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("Legacy", new WordTextBoxOptions { Vml = true });
            textBox.VmlShapeNode.SetAttribute("fillcolor", "#ff0000");
            textBox.VmlShapeNode.SetAttribute("filled", "f");

            IElement box = Assert.Single(ParseBody(document.ToHtml()).Children);

            Assert.DoesNotContain("background-color", box.GetAttribute("style"), StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_VmlTextBoxDrawsVmlDefaultOutline() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddTextBox("Legacy", new WordTextBoxOptions { Vml = true });

            IElement box = Assert.Single(ParseBody(document.ToHtml()).Children);

            Assert.Equal("officeimo-textbox", box.ClassName);
            Assert.Contains("border:0.75pt solid #000000", box.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("Legacy", box.TextContent.Trim());
        }

        [Fact]
        public void Test_WordToHtml_TextBoxParagraphWithSeveralRunsIsWrittenOnce() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("A", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            textBox.Paragraphs[0].Bold = true;
            textBox.Paragraphs[0].AddText("B");

            IElement box = Assert.Single(ParseBody(document.ToHtml()).Children);

            IElement paragraph = Assert.Single(box.Children);
            Assert.Equal("AB", paragraph.TextContent);
        }

        [Fact]
        public void Test_WordToHtml_TextBoxKeepsParagraphsInsideABlockContentControl() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("Controlled", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            var content = textBox.BoxContentNode;
            var paragraph = content.Child(WordXml.W, "p");
            var control = content.InsertBefore(content.CreateElement(WordXml.W, "sdt"), paragraph);
            var controlContent = control.Append(control.CreateElement(WordXml.W, "sdtContent"));
            var moved = paragraph.Clone();
            paragraph.Remove();
            controlContent.Append(moved);

            IElement box = Assert.Single(ParseBody(document.ToHtml()).Children);

            Assert.Equal("Controlled", box.TextContent.Trim());
        }

        [Fact]
        public void Test_WordToHtml_RunWithALineBreakBesideATextBoxKeepsTheBreak() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            WordTextBox textBox = paragraph.AddTextBox("Boxed", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            var run = textBox.DrawingNode.AncestorOrSelf(WordXml.W, "r");
            run.Append(run.CreateElement(WordXml.W, "br"));
            paragraph.AddText("After");

            IElement body = ParseBody(document.ToHtml());

            IElement? text = body.Children.FirstOrDefault(child => child.LocalName == "p");
            Assert.NotNull(text?.QuerySelector("br"));
            Assert.Equal("After", text!.TextContent);
            Assert.Equal("Boxed", body.QuerySelector("div.officeimo-textbox")?.TextContent.Trim());
        }

        [Fact]
        public void Test_WordToHtml_FloatingTextBoxKeepsItsVerticalTextAnchoring() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph("Anchor").AddTextBox("Centred", new WordTextBoxOptions { Wrapping = WordTextWrapping.TopAndBottom });
            textBox.BodyPropertiesNode.SetAttribute("anchor", "ctr");

            string? style = ParseBody(document.ToHtml()).QuerySelector("div.officeimo-textbox")?.GetAttribute("style");

            Assert.Contains("display:flex", style, StringComparison.Ordinal);
            Assert.DoesNotContain("display:block", style, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_TextBoxFillKeepsItsTransparency() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("See-through", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            textBox.FillColor = OfficeIMO.OfficeColor.Parse("#336699");
            var color = textBox.ShapePropertiesNode.Child(WordXml.A, "solidFill").Child(WordXml.A, "srgbClr");
            color.Append(color.CreateElement(WordXml.A, "alpha")).SetAttribute("val", "50000");

            string? style = ParseBody(document.ToHtml()).QuerySelector("div.officeimo-textbox")?.GetAttribute("style");

            Assert.Contains("background-color:#33669980", style, StringComparison.Ordinal);
        }

        // Text beside a text box in one run goes through the run's children in order, positional tabs and hyphen
        // controls included.
        [Fact]
        public void Test_WordToHtml_RunBesideATextBoxKeepsItsPositionalTabsAndHyphens() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("Boxed", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            var run = textBox.DrawingNode.AncestorOrSelf(WordXml.W, "r");
            run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("Left");
            var tab = run.Append(run.CreateElement(WordXml.W, "ptab"));
            tab.SetAttribute(WordXml.W, "relativeTo", "margin");
            tab.SetAttribute(WordXml.W, "alignment", "right");
            tab.SetAttribute(WordXml.W, "leader", "none");
            run.Append(run.CreateElement(WordXml.W, "t")).SetInnerText("Right");
            WordTextBox hyphenBox = document.AddParagraph().AddTextBox("Other", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            var hyphenRun = hyphenBox.DrawingNode.AncestorOrSelf(WordXml.W, "r");
            hyphenRun.Append(hyphenRun.CreateElement(WordXml.W, "noBreakHyphen"));

            IElement body = ParseBody(document.ToHtml());

            IElement[] paragraphs = body.Children.Where(child => child.LocalName == "p").ToArray();
            Assert.Equal(2, paragraphs.Length);
            Assert.NotNull(paragraphs[0].QuerySelector("span.officeimo-tab"));
            Assert.Equal("\u2011", paragraphs[1].TextContent);
        }

        // A VML text box keeps its frame when its run also holds text or a hyphen control.
        [Theory]
        [InlineData("t")]
        [InlineData("noBreakHyphen")]
        public void Test_WordToHtml_VmlTextBoxBesideRunTextKeepsItsFrame(string control) {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("Boxed", new WordTextBoxOptions { Vml = true });
            var run = textBox.VmlTextBoxNode.AncestorOrSelf(WordXml.W, "r");
            var beside = run.Append(run.CreateElement(WordXml.W, control));
            if (control == "t") beside.SetInnerText("Beside");

            IElement body = ParseBody(document.ToHtml());

            IElement box = Assert.Single(body.QuerySelectorAll("div.officeimo-textbox"));
            Assert.Equal("Boxed", box.TextContent.Trim());
            Assert.Contains(control == "t" ? "Beside" : "\u2011", body.TextContent, StringComparison.Ordinal);
        }

        // A rotated text box turns with its text.
        [Fact]
        public void Test_WordToHtml_RotatedTextBoxTurns() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("Turned", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            var properties = textBox.ShapePropertiesNode;
            var transform = properties.Child(WordXml.A, "xfrm");
            if (transform.IsNone) transform = properties.InsertBefore(properties.CreateElement(WordXml.A, "xfrm"), properties.FirstChild);
            transform.SetAttribute("rot", "5400000");

            string? style = ParseBody(document.ToHtml()).QuerySelector("div.officeimo-textbox")?.GetAttribute("style");

            Assert.Contains("transform:rotate(90deg)", style, StringComparison.Ordinal);
        }

        // A fixed-width table in a text box keeps its width rather than taking a share of the page's text column,
        // which the browser would read as a share of the box.
        [Fact]
        public void Test_WordToHtml_TextBoxTableKeepsItsFixedWidth() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("Boxed", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            WordTable table = document.AddTable(1, 1);
            table.Width = WordTableWidth.Length(OfficeIMO.OfficeLength.Points(144));
            var tableNode = table.TableNode;
            tableNode.Remove();
            textBox.BoxContentNode.Append(tableNode);
            textBox.BoxContentNode.Append(textBox.BoxContentNode.CreateElement(WordXml.W, "p"));

            IElement body = ParseBody(document.ToHtml());

            IElement exported = Assert.Single(body.QuerySelectorAll("div.officeimo-textbox table"));
            Assert.Contains("width:192px", exported.GetAttribute("style"), StringComparison.Ordinal);
        }

        // Text boxes nested deeper than the nesting limit stop the export with a clear error instead of exhausting
        // the stack.
        [Fact]
        public void Test_WordToHtml_TextBoxesNestedPastTheLimitAreRejected() {
            using WordDocument document = WordDocument.Create();
            WordTextBox textBox = document.AddParagraph().AddTextBox("Level 0", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            for (int level = 1; level < 6; level++) {
                textBox = textBox.Paragraphs[0].AddTextBox("Level " + level, new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            }

            Assert.Contains("Level 5", document.ToHtml(), StringComparison.Ordinal);
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToHtml(new WordHtmlExportOptions { MaxTableNestingDepth = 4 }));
        }
    }
}
