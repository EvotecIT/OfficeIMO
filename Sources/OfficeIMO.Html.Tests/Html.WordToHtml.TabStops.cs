using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void WordToHtml_RightTabWithDotLeader_EndsTheTextAtTheStop() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Chapter one");
            paragraph.AddTabStop(OfficeLength.Points(468), WordTabAlignment.Right, WordTabLeader.Dot);
            paragraph.AddTab();
            paragraph.AddText("5");

            IElement box = TabBoxes(document).Single();

            Assert.Equal("right", box.GetAttribute("data-word-tab-alignment"));
            Assert.Equal("9360", box.GetAttribute("data-word-tab-position"));
            Assert.Equal("dot", box.GetAttribute("data-word-tab-leader"));
            Assert.Contains("min-width:468pt", box.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("Chapter one5", box.TextContent);
            IElement filler = box.QuerySelector("span.officeimo-tab")!;
            Assert.Contains("border-bottom:1pt dotted", filler.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("5", filler.NextSibling!.TextContent);
        }

        [Fact]
        public void WordToHtml_LeftTabs_StartTheTextAtEachStopAfterTheIndent() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Name:");
            paragraph.IndentStart = OfficeLength.Points(36);
            paragraph.AddTabStop(OfficeLength.Points(144));
            paragraph.AddTabStop(OfficeLength.Points(288));
            paragraph.AddTab();
            paragraph.AddText("Ada");
            paragraph.AddTab();
            paragraph.AddText("Lovelace");

            IElement[] boxes = TabBoxes(document);

            Assert.Equal(2, boxes.Length);
            Assert.Contains("min-width:108pt", boxes[0].GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("Name:", boxes[0].TextContent);
            Assert.Contains("min-width:144pt", boxes[1].GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("Ada", boxes[1].TextContent);
            Assert.Equal("Lovelace", boxes[1].NextSibling!.TextContent);
        }

        [Fact]
        public void WordToHtml_CenterAndDecimalTabs_AlignOnTheStop() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Item");
            paragraph.AddTabStop(OfficeLength.Points(144), WordTabAlignment.Center);
            paragraph.AddTabStop(OfficeLength.Points(288), WordTabAlignment.Decimal);
            paragraph.AddTab();
            paragraph.AddText("Mid");
            paragraph.AddTab();
            paragraph.AddText("12.50");

            IElement[] boxes = TabBoxes(document);

            // The centred text starts the next box at the centre stop, drawn back by half its width.
            IElement centred = boxes[1].FirstElementChild!;
            Assert.Contains("translateX(-50%)", centred.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("Mid", centred.TextContent);
            Assert.Contains("min-width:144pt", boxes[1].GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("Mid12", boxes[1].TextContent);
            Assert.Equal(".50", boxes[1].NextSibling!.TextContent);
        }

        [Fact]
        public void WordToHtml_TabStops_ComeFromTheParagraphStyleUnlessCleared() {
            using WordDocument source = WordDocument.Create();
            foreach (bool clear in new[] { false, true }) {
                WordParagraph paragraph = source.AddParagraph("Left");
                paragraph.Style = WordParagraphStyles.ListParagraph;
                if (clear) paragraph.AddTabStop(OfficeLength.Points(468)).Alignment = WordTabAlignment.Clear;
                paragraph.AddTab();
                paragraph.AddText("Right");
            }
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                Style style = WordPackageFixture.Styles(package).Elements<Style>().Single(_ => _.StyleId == "ListParagraph");
                StyleParagraphProperties properties = style.StyleParagraphProperties ??= new StyleParagraphProperties();
                properties.Tabs = new Tabs(new TabStop { Val = TabStopValues.Right, Position = 9360 });
            });

            IElement[] paragraphs = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions())).QuerySelectorAll("p").ToArray();

            Assert.Equal("right", paragraphs[0].QuerySelector("span.officeimo-tab-stop")!.GetAttribute("data-word-tab-alignment"));
            Assert.Null(paragraphs[1].QuerySelector("span.officeimo-tab-stop"));
            Assert.Contains("tab-size:36pt", paragraphs[1].QuerySelector("span.officeimo-tab")!.GetAttribute("style"), StringComparison.Ordinal);
        }

        [Fact]
        public void WordToHtml_TabWithoutAStop_KeepsTheDefaultTabWidth() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Before");
            paragraph.AddTab();
            paragraph.AddText("After");

            string html = document.ToHtml(new WordHtmlExportOptions());

            IElement tab = new HtmlParser().ParseDocument(html).QuerySelector("p span.officeimo-tab")!;
            Assert.Equal("\t", tab.TextContent);
            Assert.Contains("white-space:pre", tab.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Contains("tab-size:36pt", tab.GetAttribute("style"), StringComparison.Ordinal);
        }

        [Fact]
        public void WordToHtml_TabInsideFormattedText_KeepsTheFormattingOnBothSides() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            paragraph.AddTabStop(OfficeLength.Points(144));
            WordParagraph run = paragraph.AddText("Bold\tText");
            run.Bold = true;

            IElement box = TabBoxes(document).Single();

            Assert.Equal("Bold", box.QuerySelector("strong")!.TextContent);
            var after = (IElement)box.NextSibling!;
            Assert.Equal(("strong", "Text"), (after.LocalName, after.TextContent));
        }

        [Fact]
        public void WordToHtml_PositionalTab_AlignsToTheTextColumn() {
            using WordDocument source = WordDocument.Create();
            source.AddParagraph("Page").AddText("1");
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                Run last = WordPackageFixture.Body(package).Descendants<Run>().Last();
                last.InsertAt(new PositionalTab {
                    Alignment = AbsolutePositionTabAlignmentValues.Right,
                    RelativeTo = AbsolutePositionTabPositioningBaseValues.Margin,
                    Leader = AbsolutePositionTabLeaderCharValues.None
                }, last.RunProperties == null ? 0 : 1);
            });

            IElement box = TabBoxes(document).Single();

            Assert.Equal("right", box.GetAttribute("data-word-tab-alignment"));
            Assert.Equal("9360", box.GetAttribute("data-word-tab-position"));
            Assert.Equal("Page1", box.TextContent);
        }

        [Fact]
        public void WordHtmlRoundTrip_KeepsTabsAndTheirStops() {
            using WordDocument source = WordDocument.Create();
            WordParagraph paragraph = source.AddParagraph("Chapter one");
            paragraph.AddTabStop(OfficeLength.Points(468), WordTabAlignment.Right, WordTabLeader.Dot);
            paragraph.AddTab();
            paragraph.AddText("5");
            WordParagraph plain = source.AddParagraph("Before");
            plain.AddTab();
            plain.AddText("After");

            string html = source.ToHtml(new WordHtmlExportOptions());
            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            WordParagraph chapter = roundTrip.Paragraphs.First(_ => _.Text.StartsWith("Chapter", StringComparison.Ordinal));
            WordParagraph[] chapterParagraphs = roundTrip.Paragraphs.Where(_ => _.ParagraphNode == chapter.ParagraphNode).ToArray();
            Assert.Equal("Chapter one\t5", string.Concat(chapterParagraphs.Select(_ => _.Text)));
            WordTabStop stop = Assert.Single(chapter.TabStops);
            Assert.Equal((OfficeLength.Points(468), WordTabAlignment.Right, WordTabLeader.Dot), (stop.Position, stop.Alignment, stop.Leader));
            WordParagraph before = roundTrip.Paragraphs.First(_ => _.Text.StartsWith("Before", StringComparison.Ordinal));
            Assert.Equal("Before\tAfter", string.Concat(roundTrip.Paragraphs.Where(_ => _.ParagraphNode == before.ParagraphNode).Select(_ => _.Text)));
            Assert.Empty(before.TabStops);
        }

        [Fact]
        public void WordToHtml_ListItemTab_GoesToItsStop() {
            using WordDocument document = WordDocument.Create();
            WordParagraph item = document.AddList(WordListStyle.Bulleted).AddItem("Item");
            item.AddTabStop(OfficeLength.Points(468), WordTabAlignment.Right, WordTabLeader.Dot);
            item.AddTab();
            item.AddText("9");

            IElement box = TabBoxes(document).Single();

            Assert.Equal("li", box.ParentElement!.LocalName);
            Assert.Equal("right", box.GetAttribute("data-word-tab-alignment"));
            Assert.Equal("Item9", box.TextContent);
        }

        [Fact]
        public void WordToHtml_DecimalTab_KeepsTheSeparatorInTheFractionsFormatting() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Total");
            paragraph.AddTabStop(OfficeLength.Points(144), WordTabAlignment.Decimal);
            paragraph.AddTab();
            paragraph.AddText("12.50").Bold = true;

            IElement box = TabBoxes(document).Single();

            Assert.Equal("12", box.QuerySelector("strong")!.TextContent);
            var fraction = (IElement)box.NextSibling!;
            Assert.Equal(("strong", ".50"), (fraction.LocalName, fraction.TextContent));
        }

        // A leader after a centred text starts after the text in the line, not under its right half.
        [Fact]
        public void WordToHtml_LeaderAfterCentredText_StartsAfterTheText() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Left");
            paragraph.AddTabStop(OfficeLength.Points(144), WordTabAlignment.Center);
            paragraph.AddTabStop(OfficeLength.Points(468), WordTabAlignment.Right, WordTabLeader.Dot);
            paragraph.AddTab();
            paragraph.AddText("Centred title");
            paragraph.AddTab();
            paragraph.AddText("7");

            IElement leaderBox = TabBoxes(document)[1];

            IElement[] children = leaderBox.Children.ToArray();
            Assert.Equal("Centred title", children[0].TextContent);
            Assert.Contains("width:max-content", children[0].GetAttribute("style"), StringComparison.Ordinal);
            Assert.Contains("border-bottom:1pt dotted", children[1].GetAttribute("style"), StringComparison.Ordinal);
            Assert.Contains("min-width:324pt", leaderBox.GetAttribute("style"), StringComparison.Ordinal);
        }

        // A picture 216pt wide runs past the 144pt stop, so its tab goes to the 288pt stop, as in Word.
        [Fact]
        public void WordToHtml_TabAfterContentWiderThanTheStop_GoesToTheNextStop() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            paragraph.AddTabStop(OfficeLength.Points(144));
            paragraph.AddTabStop(OfficeLength.Points(288));
            using (var picture = new MemoryStream(Convert.FromBase64String(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="))) {
                paragraph.AddImage(picture, OfficeLength.Points(216), OfficeLength.Points(12), new OfficeIMO.Word.WordImageOptions { FileName = "wide.png" });
            }
            paragraph.AddTab();
            paragraph.AddText("After");

            IElement box = TabBoxes(document).Single();

            Assert.Equal("5760", box.GetAttribute("data-word-tab-position"));
            Assert.Contains("min-width:288pt", box.GetAttribute("style"), StringComparison.Ordinal);
            Assert.NotNull(box.QuerySelector("img"));
        }

        [Fact]
        public void WordToHtml_TabAfterTextSurelyPastTheStop_GoesToTheNextStop() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph(new string('W', 60));
            paragraph.AddTabStop(OfficeLength.Points(72));
            paragraph.AddTabStop(OfficeLength.Points(432));
            paragraph.AddTab();
            paragraph.AddText("After");

            IElement box = TabBoxes(document).Single();

            Assert.Equal("8640", box.GetAttribute("data-word-tab-position"));
        }

        [Fact]
        public void WordToHtml_PositionalTabAtTheCurrentPosition_GetsAnEmptyBox() {
            using WordDocument source = WordDocument.Create();
            source.AddParagraph("Start");
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                Run run = WordPackageFixture.Body(package).Descendants<Run>().Single();
                run.InsertAt(new PositionalTab {
                    Alignment = AbsolutePositionTabAlignmentValues.Left,
                    RelativeTo = AbsolutePositionTabPositioningBaseValues.Margin,
                    Leader = AbsolutePositionTabLeaderCharValues.None
                }, run.RunProperties == null ? 0 : 1);
            });

            IElement box = TabBoxes(document).Single();

            Assert.Equal("0", box.GetAttribute("data-word-tab-position"));
            Assert.Contains("min-width:0pt", box.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Equal("", box.TextContent);
        }

        [Fact]
        public void WordToHtml_PositionalTabBehindTheText_StartsANewLine() {
            using WordDocument source = WordDocument.Create();
            source.AddParagraph(new string('W', 60)).AddText("Next");
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                Run last = WordPackageFixture.Body(package).Descendants<Run>().Last();
                last.InsertAt(new PositionalTab {
                    Alignment = AbsolutePositionTabAlignmentValues.Left,
                    RelativeTo = AbsolutePositionTabPositioningBaseValues.Margin,
                    Leader = AbsolutePositionTabLeaderCharValues.None
                }, last.RunProperties == null ? 0 : 1);
            });

            IElement box = TabBoxes(document).Single();
            IElement? line = box.ParentElement;

            Assert.NotNull(line);
            Assert.Equal("officeimo-tab-line", line!.ClassName);
            Assert.Contains("display:flex", line.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Same(box, line.FirstElementChild);
            Assert.Equal("0", box.GetAttribute("data-word-tab-position"));
            Assert.Equal("Next", line.TextContent);
            Assert.Equal(new string('W', 60) + "Next", line.ParentElement!.TextContent);
        }

        // A blockquote exported without indents starts its later lines at the text column's edge, so the line a
        // positional tab starts measures its stops from there, not from the Word indent the HTML leaves out.
        [Fact]
        public void WordToHtml_PositionalTabLine_StartsWhereTheExportedLinesStart() {
            using WordDocument source = WordDocument.Create();
            WordParagraph paragraph = source.AddParagraph(new string('W', 60));
            paragraph.IndentStart = OfficeLength.Points(36);
            paragraph.Borders.LeftStyle = WordBorderStyle.Single;
            paragraph.AddTabStop(OfficeLength.Points(144));
            paragraph.AddText("B");
            paragraph.AddTab();
            paragraph.AddText("C");
            using WordDocument document = InsertPositionalTabsBefore(source, "B");

            IElement[] boxes = new HtmlParser()
                .ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeParagraphIndentationStyles = false }))
                .QuerySelectorAll("blockquote span.officeimo-tab-stop").ToArray();

            Assert.Equal(2, boxes.Length);
            Assert.Equal("B", boxes[1].TextContent);
            Assert.Contains("min-width:144pt", boxes[1].GetAttribute("style"), StringComparison.Ordinal);
        }

        // Each positional tab behind the text starts its own line after the one before, not a line inside it.
        [Fact]
        public void WordToHtml_TwoPositionalTabsBehindTheText_StartTwoLines() {
            using WordDocument source = WordDocument.Create();
            WordParagraph paragraph = source.AddParagraph(new string('W', 60));
            paragraph.AddText("B" + new string('W', 60));
            paragraph.AddText("C");
            using WordDocument document = InsertPositionalTabsBefore(source, "B" + new string('W', 60), "C");

            IElement element = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions()))
                .QuerySelectorAll("p").Single(_ => _.QuerySelector("span.officeimo-tab-line") != null);
            IElement[] lines = element.QuerySelectorAll("span.officeimo-tab-line").ToArray();

            Assert.Equal(2, lines.Length);
            Assert.All(lines, _ => Assert.Same(element, _.ParentElement));
            Assert.Equal("B" + new string('W', 60), lines[0].TextContent);
            Assert.Equal("C", lines[1].TextContent);
        }

        // A list item's text starts at its level's indent, so its stops are measured from there.
        [Fact]
        public void WordToHtml_ListItemTab_MeasuresTheStopFromTheLevelIndent() {
            using WordDocument document = WordDocument.Create();
            WordList list = document.AddList(WordListStyle.Bulleted);
            WordParagraph item = list.AddItem("Item");
            item.AddTabStop(OfficeLength.Points(468), WordTabAlignment.Right);
            item.AddTab();
            item.AddText("9");
            double levelIndent = list.Numbering.Levels[0].IndentationLeft.ToPoints();
            Assert.True(levelIndent > 0);

            IElement box = TabBoxes(document).Single();

            Assert.Contains("min-width:" + (468 - levelIndent).ToString(System.Globalization.CultureInfo.InvariantCulture) + "pt",
                box.GetAttribute("style"), StringComparison.Ordinal);
        }

        // Flex layout drops a child that is only white space, so the space between formatted runs would vanish.
        [Fact]
        public void WordToHtml_TabLayout_KeepsSpacesBetweenFormattedRuns() {
            using WordDocument source = WordDocument.Create();
            WordParagraph paragraph = source.AddParagraph(new string('W', 60));
            paragraph.AddTabStop(OfficeLength.Points(400), WordTabAlignment.Right);
            paragraph.AddText("Bold").Bold = true;
            paragraph.AddText(" ");
            paragraph.AddText("Italic").Italic = true;
            paragraph.AddTab();
            paragraph.AddText("Last").Bold = true;
            paragraph.AddText(" ");
            paragraph.AddText("Word").Italic = true;
            using WordDocument document = InsertPositionalTabsBefore(source, "Bold");

            IDocument html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions()));
            IElement[] flexContainers = html.QuerySelectorAll("span.officeimo-tab-stop, span.officeimo-tab-line").ToArray();

            Assert.NotEmpty(flexContainers);
            Assert.All(flexContainers, container =>
                Assert.DoesNotContain(container.ChildNodes, node => node is IText text && string.IsNullOrWhiteSpace(text.Data)));
            Assert.Contains("Bold Italic", html.QuerySelector("span.officeimo-tab-line")!.TextContent, StringComparison.Ordinal);
            Assert.EndsWith("Last Word", html.QuerySelector("span.officeimo-tab-line")!.TextContent, StringComparison.Ordinal);
        }

        // A paragraph's first-line indent is inherited, and every block the tab layout makes would indent its text again.
        [Fact]
        public void WordToHtml_TabLayout_DoesNotRepeatTheFirstLineIndent() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Name");
            paragraph.FirstLineIndent = OfficeLength.Points(18);
            paragraph.AddTabStop(OfficeLength.Points(144), WordTabAlignment.Center);
            paragraph.AddTab();
            paragraph.AddText("Mid");

            IElement box = TabBoxes(document).Single();
            IElement centred = (IElement)box.NextSibling!;

            Assert.Contains("text-indent:0", box.GetAttribute("style"), StringComparison.Ordinal);
            Assert.Contains("text-indent:0", centred.GetAttribute("style"), StringComparison.Ordinal);
        }

        // Word stops a tab at the left indent of a paragraph with a hanging indent, unless an older layout's
        // compatibility option turns that stop off.
        [Theory]
        [InlineData(false, 720, "18pt")]
        [InlineData(true, 2880, "126pt")]
        public void WordToHtml_HangingIndent_AddsAStopAtTheLeftIndent(bool turnedOff, int position, string width) {
            using WordDocument document = WordDocument.Create();
            if (turnedOff) {
                document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
                document.CompatibilitySettings.DoNotUseIndentAsNumberingTabStop = true;
            }
            WordParagraph paragraph = document.AddParagraph("A");
            paragraph.IndentStart = OfficeLength.Points(36);
            paragraph.HangingIndent = OfficeLength.Points(18);
            paragraph.AddTabStop(OfficeLength.Points(144));
            paragraph.AddTab();
            paragraph.AddText("B");

            IElement box = TabBoxes(document).First();

            Assert.Equal(position.ToString(System.Globalization.CultureInfo.InvariantCulture), box.GetAttribute("data-word-tab-position"));
            Assert.Contains("min-width:" + width, box.GetAttribute("style"), StringComparison.Ordinal);
        }

        // A positional tab relative to the indents goes to the indented edge: the right one for a right tab.
        [Fact]
        public void WordToHtml_PositionalTabRelativeToTheIndent_StopsAtTheIndentedEdge() {
            using WordDocument source = WordDocument.Create();
            WordParagraph paragraph = source.AddParagraph("A");
            paragraph.IndentEnd = OfficeLength.Points(36);
            paragraph.AddText("B");
            using WordDocument document = WordPackageFixture.Edit(source, package => {
                Run run = WordPackageFixture.Body(package).Descendants<Run>().Single(_ => _.InnerText == "B");
                run.InsertAt(new PositionalTab {
                    Alignment = AbsolutePositionTabAlignmentValues.Right,
                    RelativeTo = AbsolutePositionTabPositioningBaseValues.Indent,
                    Leader = AbsolutePositionTabLeaderCharValues.None
                }, run.RunProperties == null ? 0 : 1);
            });

            IElement box = TabBoxes(document).Single();

            Assert.Equal("8640", box.GetAttribute("data-word-tab-position"));
        }

        private static WordDocument InsertPositionalTabsBefore(WordDocument source, params string[] runTexts) =>
            WordPackageFixture.Edit(source, package => {
                foreach (string runText in runTexts) {
                    Run run = WordPackageFixture.Body(package).Descendants<Run>().Single(_ => _.InnerText == runText);
                    run.InsertAt(new PositionalTab {
                        Alignment = AbsolutePositionTabAlignmentValues.Left,
                        RelativeTo = AbsolutePositionTabPositioningBaseValues.Margin,
                        Leader = AbsolutePositionTabLeaderCharValues.None
                    }, run.RunProperties == null ? 0 : 1);
                }
            });

        private static IElement[] TabBoxes(WordDocument document) =>
            new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions())).QuerySelectorAll("span.officeimo-tab-stop").ToArray();
    }
}
