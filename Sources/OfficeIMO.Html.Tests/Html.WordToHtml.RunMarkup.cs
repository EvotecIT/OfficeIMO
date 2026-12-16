using AngleSharp.Dom;
using OfficeIMO;
using OfficeIMO.Html;
using Math = DocumentFormat.OpenXml.Math;
using Wordprocessing = DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        private static IDocument ParseWordHtml(WordDocument document, WordHtmlExportOptions? options = null) =>
            new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ToHtml(options ?? new WordHtmlExportOptions()));

        // Word splits text into runs by editing history; runs that look the same become one element.
        [Fact]
        public void Test_WordToHtml_RunMarkup_SameFormatRunsBecomeOneElement() {
            using var document = WordDocument.Create();
            var paragraph = document.AddParagraph("Lead ");
            foreach (string text in new[] { "one ", "two ", "three" }) {
                var run = paragraph.AddText(text);
                run.Bold = true;
                run.Color = OfficeColor.Parse("c00000");
            }

            var html = ParseWordHtml(document);

            var element = html.QuerySelectorAll("p").Single(_ => _.TextContent == "Lead one two three");
            var span = Assert.Single(element.QuerySelectorAll("span"));
            Assert.Equal("color:#c00000", span.GetAttribute("style"));
            var strong = Assert.Single(element.QuerySelectorAll("strong"));
            Assert.Same(span, strong.ParentElement);
            Assert.Equal("one two three", Assert.Single(strong.ChildNodes).TextContent);
        }

        // Size, capitalisation, colour, character style and language share the run's one span.
        [Fact]
        public void Test_WordToHtml_RunMarkup_RunFormattingSharesOneSpan() {
            using var document = WordDocument.Create();
            var run = document.AddParagraph().AddText("Formatted");
            run.FontSize = OfficeLength.Points(14);
            run.Capitalization = OfficeCapitalization.SmallCaps;
            run.Color = OfficeColor.Parse("1f4e79");
            run.Highlight = WordHighlightColor.Yellow;

            var html = ParseWordHtml(document);

            var span = Assert.Single(html.QuerySelectorAll("p span"));
            Assert.Equal("Formatted", span.TextContent);
            string style = span.GetAttribute("style")!;
            Assert.Contains("font-size:14pt", style);
            Assert.Contains("font-variant:small-caps", style);
            Assert.Contains("color:#1f4e79", style);
            Assert.Contains("background-color:", style);
        }

        // A font most runs repeat goes on body; only runs in another font name it.
        [Fact]
        public void Test_WordToHtml_RunMarkup_DominantRunFontMovesToBody() {
            using var document = WordDocument.Create();
            for (int i = 0; i < 3; i++) {
                document.AddParagraph().AddText($"Body paragraph {i} in the font every run repeats.").FontFamily = "Arial";
            }
            document.AddParagraph().AddText("Serif").FontFamily = "Georgia";
            var heading = document.AddParagraph();
            heading.Style = WordParagraphStyle.Heading1;
            heading.AddText("Heading").FontFamily = "Arial";

            var html = ParseWordHtml(document);

            Assert.Equal("font-family:\"Arial\", sans-serif;line-height:1.2409", html.Body!.GetAttribute("style"));
            Assert.DoesNotContain(html.QuerySelectorAll("p span"), _ => (_.GetAttribute("style") ?? string.Empty).Contains("Arial"));
            Assert.Contains(html.QuerySelectorAll("p span"), _ => _.TextContent == "Serif" && (_.GetAttribute("style") ?? string.Empty).Contains("Georgia"));
            // Heading CSS names its own font, so the run's direct font stays.
            Assert.Equal("font-family:\"Arial\", sans-serif", html.QuerySelector("h1 span")!.GetAttribute("style"));
        }

        // Runs that name no font keep Normal's font when body carries the dominant one.
        [Fact]
        public void Test_WordToHtml_RunMarkup_RunsWithoutFontKeepNormalFont() {
            using var document = WordDocument.Create();
            document.AddParagraph().AddText("A long paragraph whose runs all name the Arial font directly.").FontFamily = "Arial";
            document.AddParagraph("Plain");

            var html = ParseWordHtml(document);

            Assert.Equal("font-family:\"Arial\", sans-serif;line-height:1.2409", html.Body!.GetAttribute("style"));
            var plain = html.QuerySelectorAll("p").Single(_ => _.TextContent == "Plain");
            string? style = plain.QuerySelector("span")?.GetAttribute("style");
            Assert.NotNull(style);
            Assert.StartsWith("font-family:", style);
            Assert.DoesNotContain("Arial", style);
            // Its lines are spaced in Normal's font too, not the body's.
            Assert.Contains("line-height:", plain.GetAttribute("style") ?? string.Empty);
        }

        // Without a dominant font, direct fonts stay on their runs and body names none.
        [Fact]
        public void Test_WordToHtml_RunMarkup_NoDominantFontKeepsRunFonts() {
            using var document = WordDocument.Create();
            document.AddParagraph().AddText("Short").FontFamily = "Arial";
            document.AddParagraph("A longer paragraph that names no font of its own.");

            var html = ParseWordHtml(document);

            Assert.Null(html.Body!.GetAttribute("style"));
            Assert.Equal("font-family:\"Arial\", sans-serif", html.QuerySelectorAll("p span").Single(_ => _.TextContent == "Short").GetAttribute("style"));
        }

        private static WordDocument CreateArialDominantDocument() {
            var document = WordDocument.Create();
            document.AddParagraph().AddText("A long paragraph whose runs all name the Arial font directly, so Arial goes on body.").FontFamily = "Arial";
            return document;
        }

        private static string? NearestFontFamily(IElement element) {
            for (IElement? current = element; current != null; current = current.ParentElement) {
                string? style = current.GetAttribute("style");
                if (style != null && style.Contains("font-family:", StringComparison.Ordinal)) return style;
            }
            return null;
        }

        // Text beside an equation follows Normal's font, like any run that names no font.
        [Fact]
        public void Test_WordToHtml_RunMarkup_EquationAdjacentTextKeepsNormalFont() {
            using WordDocument document = CreateArialDominantDocument();
            document.AddParagraph().Edit(xml => xml.Append(new Wordprocessing.Hyperlink(
                new Wordprocessing.Run(new Wordprocessing.Text("before ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                new Math.OfficeMath(new Math.Run(new Math.Text("x")))) {
                Anchor = "target"
            }));

            var html = ParseWordHtml(document);

            Assert.Contains("Arial", html.Body!.GetAttribute("style"));
            var text = html.QuerySelectorAll("a span").Single(_ => _.TextContent == "before ");
            string? font = NearestFontFamily(text);
            Assert.NotNull(font);
            Assert.DoesNotContain("Arial", font);
        }

        // Ruby text follows Normal's font, like any run that names no font.
        [Fact]
        public void Test_WordToHtml_RunMarkup_RubyKeepsNormalFont() {
            using WordDocument document = CreateArialDominantDocument();
            document.AddParagraph().Edit(xml => xml.Append(new Wordprocessing.Run(new Wordprocessing.Ruby(
                new Wordprocessing.RubyProperties(),
                new Wordprocessing.RubyContent(new Wordprocessing.Run(new Wordprocessing.Text("kan"))),
                new Wordprocessing.RubyBase(new Wordprocessing.Run(new Wordprocessing.Text("Kanji")))))));

            var html = ParseWordHtml(document);

            string? font = NearestFontFamily(html.QuerySelector("ruby")!);
            Assert.NotNull(font);
            Assert.DoesNotContain("Arial", font);
        }

        // A paragraph class that names a font supplies it, even when body carries the same font.
        [Fact]
        public void Test_WordToHtml_RunMarkup_ParagraphClassFontIsNotOverriddenByNormal() {
            using WordDocument document = CreateArialDominantDocument();
            WordPartXml.EditStyles(document, styles => styles.Append(new Wordprocessing.Style(
                new Wordprocessing.StyleName { Val = "Arial Body" },
                new Wordprocessing.StyleRunProperties(new Wordprocessing.RunFonts { Ascii = "Arial", HighAnsi = "Arial" })) {
                Type = Wordprocessing.StyleValues.Paragraph,
                StyleId = "ArialBody"
            }));
            document.AddParagraph("Styled").StyleId("ArialBody");

            var html = ParseWordHtml(document, new WordHtmlExportOptions { IncludeParagraphClasses = true });

            var paragraph = html.QuerySelectorAll("p").Single(_ => _.TextContent == "Styled");
            Assert.Equal("ArialBody", paragraph.GetAttribute("class"));
            Assert.DoesNotContain(paragraph.QuerySelectorAll("span"), _ => (_.GetAttribute("style") ?? string.Empty).Contains("font-family"));
        }

        private static void AddGeorgiaStyle(WordDocument document, string styleId, Wordprocessing.StyleValues type) =>
            WordPartXml.EditStyles(document, styles => styles.Append(new Wordprocessing.Style(
                new Wordprocessing.StyleName { Val = styleId },
                new Wordprocessing.StyleRunProperties(new Wordprocessing.RunFonts { Ascii = "Georgia", HighAnsi = "Georgia" })) {
                Type = type,
                StyleId = styleId
            }));

        // List items and definition terms carry no paragraph class, so their runs name the style's font themselves.
        [Fact]
        public void Test_WordToHtml_RunMarkup_ListAndDefinitionItemsKeepParagraphStyleFont() {
            using WordDocument document = CreateArialDominantDocument();
            AddGeorgiaStyle(document, "GeorgiaList", Wordprocessing.StyleValues.Paragraph);
            AddGeorgiaStyle(document, "HtmlDefinitionTerm", Wordprocessing.StyleValues.Paragraph);
            WordList list = document.AddList(WordListStyle.Bulleted);
            list.AddItem("Item").StyleId("GeorgiaList");
            document.AddParagraph("Term").StyleId("HtmlDefinitionTerm");

            var html = ParseWordHtml(document, new WordHtmlExportOptions { IncludeParagraphClasses = true });

            foreach (string selector in new[] { "li", "dt" }) {
                IElement item = html.QuerySelector(selector)!;
                Assert.Null(item.GetAttribute("class"));
                IElement text = item.Descendants<IText>().Single(_ => _.Data.Trim().Length > 0).ParentElement!;
                Assert.Contains("Georgia", NearestFontFamily(text));
            }
        }

        // Ruby writes no character class, so its text names the character style's font itself.
        [Fact]
        public void Test_WordToHtml_RunMarkup_RubyKeepsCharacterStyleFont() {
            using WordDocument document = CreateArialDominantDocument();
            AddGeorgiaStyle(document, "GeorgiaChar", Wordprocessing.StyleValues.Character);
            document.AddParagraph().Edit(xml => xml.Append(new Wordprocessing.Run(
                new Wordprocessing.RunProperties(new Wordprocessing.RunStyle { Val = "GeorgiaChar" }),
                new Wordprocessing.Ruby(
                    new Wordprocessing.RubyProperties(),
                    new Wordprocessing.RubyContent(new Wordprocessing.Run(new Wordprocessing.Text("kan"))),
                    new Wordprocessing.RubyBase(new Wordprocessing.Run(new Wordprocessing.Text("Kanji")))))));

            var html = ParseWordHtml(document, new WordHtmlExportOptions { IncludeRunClasses = true });

            Assert.Contains("Georgia", NearestFontFamily(html.QuerySelector("ruby")!));
        }

        // A run whose character class is not written names its character style's font, which wins over the font its
        // paragraph's class supplies.
        [Fact]
        public void Test_WordToHtml_RunMarkup_CharacterStyleFontWinsOverParagraphClassFont() {
            using WordDocument document = CreateArialDominantDocument();
            WordPartXml.EditStyles(document, styles => styles.Append(new Wordprocessing.Style(
                new Wordprocessing.StyleName { Val = "Calibri Body" },
                new Wordprocessing.StyleRunProperties(new Wordprocessing.RunFonts { Ascii = "Calibri", HighAnsi = "Calibri" })) {
                Type = Wordprocessing.StyleValues.Paragraph,
                StyleId = "CalibriBody"
            }));
            AddGeorgiaStyle(document, "GeorgiaChar", Wordprocessing.StyleValues.Character);
            document.AddParagraph().StyleId("CalibriBody").Edit(xml => xml.Append(new Wordprocessing.Run(
                new Wordprocessing.RunProperties(new Wordprocessing.RunStyle { Val = "GeorgiaChar" }),
                new Wordprocessing.Text("Styled"))));

            var html = ParseWordHtml(document, new WordHtmlExportOptions { IncludeParagraphClasses = true, IncludeRunClasses = false });

            IElement text = html.QuerySelectorAll("p").Single(_ => _.TextContent == "Styled")
                .Descendants<IText>().Single().ParentElement!;
            Assert.Contains("Georgia", NearestFontFamily(text));
        }

        // A fragment has no body, so its runs keep their own fonts.
        [Fact]
        public void Test_WordToHtml_RunMarkup_FragmentKeepsRunFonts() {
            using WordDocument document = CreateArialDominantDocument();
            var options = new WordHtmlExportOptions();
            options.DocumentOutput.Shell = OfficeHtmlShell.Fragment;
            options.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.None;

            string fragment = document.ToHtml(options);
            Assert.Contains("font-family:&quot;Arial&quot;", fragment);

            var forced = new WordHtmlExportOptions { FontFamily = "Georgia" };
            forced.DocumentOutput.Shell = OfficeHtmlShell.Fragment;
            forced.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.None;
            using WordDocument plain = WordDocument.Create();
            plain.AddParagraph("Plain text");
            Assert.Contains("Georgia", plain.ToHtml(forced));
        }

        // Each quotation keeps its own quotation marks.
        [Fact]
        public void Test_WordToHtml_RunMarkup_AdjacentQuotationsStaySeparate() {
            using WordDocument document = OfficeIMO.Html.HtmlConversionDocument.Parse("<p><q>one</q><q>two</q></p>").ToWord();

            var html = ParseWordHtml(document);

            Assert.Equal(new[] { "one", "two" }, html.QuerySelectorAll("p q").Select(_ => _.TextContent).ToArray());
        }

        // One semicolon sits between each pair of declarations and none follows the last, so a styled run's span
        // costs the budget exactly what it adds to the output.
        [Fact]
        public void Test_WordToHtml_RunMarkup_OutputBudgetCountsOnlyEmittedSeparators() {
            (long Minimum, int Length) Measure(bool styled) {
                using WordDocument document = WordDocument.Create();
                var run = document.AddParagraph().AddText("x");
                if (styled) run.FontSize = OfficeLength.Points(14);
                var options = new WordHtmlExportOptions();
                options.DocumentOutput.Shell = OfficeHtmlShell.Fragment;
                options.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.None;
                int length = document.ToHtml(options).Length;
                long low = 1, high = length * 8L;
                while (low < high) {
                    long middle = (low + high) / 2;
                    options.MaxOutputCharacters = middle;
                    try {
                        document.ToHtml(options);
                        high = middle;
                    } catch (OfficeLimitExceededException) {
                        low = middle + 1;
                    }
                }
                return (low, length);
            }

            (long plain, int plainLength) = Measure(styled: false);
            (long sized, int sizedLength) = Measure(styled: true);

            Assert.Equal(sizedLength - plainLength, sized - plain);
        }
    }
}
