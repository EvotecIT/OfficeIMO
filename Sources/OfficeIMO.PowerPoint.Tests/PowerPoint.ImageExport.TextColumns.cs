using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {
        private const double TextFrameLeft = 40D, TextFrameTop = 30D, TextFrameWidth = 200D, TextFrameHeight = 100D;

        // Measured in PowerPoint. Text ends a line at any letter only where a word is wider than the frame, so the frames hold each part.
        [Theory]
        [InlineData("AAAAAAAA-BBBBBBBB", "AAAAAAAA-|BBBBBBBB")]
        [InlineData("AAAAAAAA\u2014BBBBBBBB", "AAAAAAAA\u2014|BBBBBBBB")]
        [InlineData("AAAAAAAA\u00ADBBBBBBBB", "AAAAAAAA-|BBBBBBBB")]
        [InlineData("A\u00ADB", "AB")]
        [InlineData("AAAAAA AAAA/BBBBB", "AAAAAA|AAAA/BBBBB")]
        [InlineData("AAAAAA BBBB\u00A0CCCC", "AAAAAA|BBBB CCCC")]
        public void PowerPointSlide_EndsLinesInsideWordsWherePowerPointDoes(string text, string expected) {
            IReadOnlyList<PowerPointTextSpanInfo> spans = ReadTextFrame(text, box => box.Width = OfficeLength.Points(90D));
            Assert.Equal(expected, string.Join("|", ReadLines(spans)));
        }

        [Fact]
        public void PowerPointSlide_KeepsJapaneseCommasOffTheStartOfALineOnlyInTextMarkedAsJapanese() {
            Assert.False(StartsWithComma(box => box.Paragraphs[0].Runs[0].Language = "ja-JP"));
            Assert.True(StartsWithComma(box => box.Paragraphs[0].Runs[0].Language = "en-US"));
            Assert.False(StartsWithComma(box => {
                box.Paragraphs[0].Runs[0].Language = null;
                box.Paragraphs[0].Element.GetOrPrependChild(OfficeXmlNamespaces.DrawingML, "pPr").GetOrPrependChild(OfficeXmlNamespaces.DrawingML, "defRPr").SetAttribute("lang", "ja-JP");
            }));

            static bool StartsWithComma(Action<PowerPointTextBox> mark) {
                bool found = false;
                for (double width = 40D; width <= 140D; width += 5D) {
                    found |= ReadLines(ReadTextFrame("\u65E5\u672C\u8A9E\u3001\u65E5\u672C\u8A9E\u3001\u65E5\u672C\u8A9E", box => {
                        box.Width = OfficeLength.Points(width);
                        mark(box);
                    })).Any(line => line.StartsWith("\u3001", StringComparison.Ordinal));
                }
                return found;
            }
        }

        [Fact]
        public void LinesEndAtTheRightMarginOfTheirParagraph() {
            string words = string.Join(" ", Enumerable.Repeat("word", 20));
            IReadOnlyList<string> narrowed = ReadLines(ReadTextFrame(words, box =>
                box.Paragraphs[0].Element.GetOrPrependChild(OfficeXmlNamespaces.DrawingML, "pPr").SetAttribute("marR", "1016000")));
            // A margin of 80 points breaks the lines where a frame that is 80 points narrower does.
            Assert.Equal(ReadLines(ReadTextFrame(words, box => box.Width = OfficeLength.Points(TextFrameWidth - 80D))), narrowed);
            Assert.NotEqual(ReadLines(ReadTextFrame(words, _ => { })), narrowed);
        }

        private static IReadOnlyList<string> ReadLines(IReadOnlyList<PowerPointTextSpanInfo> spans) => spans.GroupBy(span => Math.Round(span.Y, 2))
            .OrderByDescending(line => line.Key).Select(line => string.Concat(line.OrderBy(span => span.X).Select(span => span.Text)).Trim()).ToList();

        // Ten lines of 20 points fit 170 points at 85 percent, which is 17 points, with a fifth less line spacing.
        [Theory]
        [InlineData(1, OfficeDrawingTextDirection.Horizontal)]
        [InlineData(2, OfficeDrawingTextDirection.Horizontal)]
        [InlineData(1, OfficeDrawingTextDirection.Vertical)]
        public void TextThatShrinksTakesTheStepPowerPointTakes(int columns, OfficeDrawingTextDirection direction) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            bool turned = direction != OfficeDrawingTextDirection.Horizontal;
            double length = 170D / columns;
            PowerPointTextBox box = presentation.AddSlide().AddTextBox("A", OfficeLength.Points(20D), OfficeLength.Points(20D),
                OfficeLength.Points(turned ? length : 200D), OfficeLength.Points(turned ? 200D : length));
            box.TextMargins(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero);
            for (int line = 1; line < 10; line++) box.AddParagraph("A");
            box.FontSize = OfficeLength.Points(20D);
            if (columns > 1) box.TextColumnCount = columns;
            if (turned) box.TextDirection = direction;
            box.TextAutoFit = PowerPointTextAutoFit.Normal;

            AssertDrawn();
            presentation.ToBytes();
            Assert.Equal((85D, 20D), (box.TextAutoFitOptions!.Value.FontScalePercent!.Value, box.TextAutoFitOptions!.Value.LineSpaceReductionPercent!.Value));
            AssertDrawn();

            void AssertDrawn() {
                IReadOnlyList<PowerPointTextSpanInfo> spans = presentation.Slides[0].CreateVisualSnapshot().TextSpans;
                Assert.Equal(10, spans.Count);
                Assert.All(spans, span => Assert.Equal(17D, span.FontSize, 3));
                Assert.Equal(17D * 0.96D, turned ? spans[0].X - spans[1].X : spans[0].Y - spans[1].Y, 2);
            }
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        public void PowerPointSlide_ContinuesTextInTheNextColumn(int paragraphs) {
            string[] words = Enumerable.Range(10, 24 / paragraphs).Select(number => "word" + number).ToArray();
            IReadOnlyList<PowerPointTextSpanInfo> spans = ReadTextFrame(string.Join(" ", words), box => {
                box.TextColumnCount = 2;
                box.TextColumnSpacing = OfficeLength.Points(20D);
                for (int i = 1; i < paragraphs; i++) box.AddParagraph(string.Join(" ", words));
            });

            // Two columns of 90 points with 20 points between them.
            List<PowerPointTextSpanInfo> first = spans.Where(span => span.X < TextFrameLeft + 90D).ToList();
            List<PowerPointTextSpanInfo> second = spans.Where(span => span.X >= TextFrameLeft + 90D).ToList();
            Assert.NotEmpty(second);
            Assert.Equal(TextFrameLeft + 110D, second.Min(span => span.X), 1);
            Assert.All(first, span => Assert.True(span.X + span.Advance <= TextFrameLeft + 90.1D));
            Assert.Equal(first.Max(span => span.Y), second.Max(span => span.Y), 1);
            Assert.All(spans, span => Assert.InRange(SlideHeight - span.Y, TextFrameTop, TextFrameTop + TextFrameHeight));
            Assert.Equal(string.Join(" ", Enumerable.Repeat(words, paragraphs).SelectMany(word => word)),
                string.Join(" ", first.Concat(second).Select(span => span.Text)));
        }

        [Theory]
        [InlineData("AAAAAAAA\u00ADBBBBBBBB", false, "AAAAAAAA-|BBBBBBBB")]
        [InlineData("AAAAAAAA\u00ADBBBBBBBB", true, "BBBBBBBB|AAAAAAAA-")]
        [InlineData("A\n\u00ADB", false, "A|B")]
        public void PowerPointSlide_EndsAColumnWithTheHyphenOfASoftHyphen(string text, bool rightToLeft, string expected) {
            IReadOnlyList<PowerPointTextSpanInfo> spans = ReadTextFrame(string.Empty, box => {
                string[] lines = text.Split('\n');
                box.Paragraphs[0].Text = lines[0];
                for (int line = 1; line < lines.Length; line++) { box.Paragraphs[0].AddLineBreak(); box.Paragraphs[0].AddText(lines[line]); }
                box.FontSize = OfficeLength.Points(11D);
                box.TextColumnCount = 2;
                box.TextColumnSpacing = OfficeLength.Points(20D);
                box.Height = OfficeLength.Points(14D);
                if (rightToLeft) box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "txBody").Child(OfficeXmlNamespaces.DrawingML, "bodyPr").SetAttribute("rtlCol", "1");
            });
            Assert.Equal(expected, string.Join("|", spans.GroupBy(span => span.X >= TextFrameLeft + 100D)
                .OrderBy(column => column.Key).Select(column => string.Concat(column.OrderBy(span => span.X).Select(span => span.Text)))));
        }

        [Theory]
        [InlineData(OfficeTextVerticalAlignment.Top)]
        [InlineData(OfficeTextVerticalAlignment.Center)]
        [InlineData(OfficeTextVerticalAlignment.Bottom)]
        public void PowerPointSlide_GrowsTheFrameOfAShapeWithItsText(OfficeTextVerticalAlignment anchor) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTextBox box = presentation.AddSlide().AddTextBox("A", OfficeLength.Points(20D), OfficeLength.Points(200D), OfficeLength.Points(100D), OfficeLength.Points(20D));
            for (int line = 1; line < 5; line++) box.AddParagraph("A");
            box.TextMargins(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero);
            box.FontSize = OfficeLength.Points(20D);
            box.FillColor = OfficeColor.Blue;
            box.TextVerticalAlignment = anchor;
            box.TextAutoFit = PowerPointTextAutoFit.Shape;

            // Five lines of 24 points need 100 points more than the frame has.
            OfficeDrawingShape frame = Assert.Single(presentation.Slides[0].CreateVisualSnapshot().Drawing.Shapes, shape => shape.Shape.FillColor == OfficeColor.Blue);
            Assert.Equal(120D, frame.Shape.Height, 1);
            Assert.Equal(anchor switch { OfficeTextVerticalAlignment.Top => 200D, OfficeTextVerticalAlignment.Center => 150D, _ => 100D }, frame.Y, 1);
        }

        [Theory]
        [InlineData(OfficeDrawingTextDirection.Vertical, false)]
        [InlineData(OfficeDrawingTextDirection.Vertical270, false)]
        [InlineData(OfficeDrawingTextDirection.Vertical, true)]
        public void PowerPointSlide_TurnsTextInsideItsShape(OfficeDrawingTextDirection direction, bool turnsShape) {
            IReadOnlyList<PowerPointTextSpanInfo> spans = ReadTextFrame("one two three four five six seven eight nine ten", box => {
                box.TextDirection = direction;
                if (turnsShape) box.Rotation = 180D;
            });
            bool down = direction == OfficeDrawingTextDirection.Vertical != turnsShape;

            Assert.True(spans.Count > 1);
            Assert.All(spans, span => Assert.Equal(down ? -90D : 90D, span.RotationDegrees, 3));
            // Text that reads down starts at the top right, and text that reads up at the bottom left.
            PowerPointTextSpanInfo start = spans[0];
            Assert.Equal(down ? TextFrameTop : TextFrameTop + TextFrameHeight, SlideHeight - start.Y, 1);
            Assert.InRange(start.X, down ? TextFrameLeft + TextFrameWidth - 15D : TextFrameLeft, down ? TextFrameLeft + TextFrameWidth : TextFrameLeft + 15D);
            Assert.True(down ? spans[spans.Count - 1].X < start.X : spans[spans.Count - 1].X > start.X);
        }

        // PowerPoint puts a tab on the next stop of the paragraph, or on the next multiple of 72 points behind the last one.
        [Theory]
        [InlineData("A\tB", OfficeTabAlignment.Left, 72D)]
        [InlineData("A\tB", OfficeTabAlignment.Left, 50D, 50D)]
        [InlineData("A\tB", OfficeTabAlignment.Right, 50D, 50D)]
        [InlineData("A\t\tB", OfficeTabAlignment.Left, 72D, 50D)]
        [InlineData("A\tB", OfficeTabAlignment.Left, 72D, null, 50D)]
        public void PowerPointSlide_PlacesTabsAtTheStopsOfTheParagraph(string text, OfficeTabAlignment alignment, double expected, double? stop = null,
            double? widthWithoutWrapping = null) {
            PowerPointTextSpanInfo end = ReadTextFrame(text, box => {
                if (widthWithoutWrapping is { } width) {
                    box.Width = OfficeLength.Points(width);
                    box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "txBody").Child(OfficeXmlNamespaces.DrawingML, "bodyPr").SetAttribute("wrap", "none");
                }
                if (stop is { } position) box.Paragraphs[0].SetTabStops(new[] { new PowerPointTabStop(OfficeLength.Points(position), alignment) });
            }, overflows: widthWithoutWrapping != null).Single(span => span.Text.Trim() == "B");

            Assert.Equal(expected, end.X - TextFrameLeft + (alignment == OfficeTabAlignment.Right ? end.Advance : 0D), 1);
        }

        [Fact]
        public void PowerPointSlide_LeavesOutTabStopsBeforeTheTextOfADamagedFile() {
            PowerPointTextSpanInfo end = ReadTextFrame("A\tB", box => {
                box.Paragraphs[0].SetTabStops(new[] { new PowerPointTabStop(OfficeLength.Points(50D)) });
                var properties = box.Paragraphs[0].Element.GetOrPrependChild(OfficeXmlNamespaces.DrawingML, "pPr");
                properties.Child(OfficeXmlNamespaces.DrawingML, "tabLst").Child(OfficeXmlNamespaces.DrawingML, "tab").SetAttribute("pos", "-127000");
            }).Single(span => span.Text.Trim() == "B");

            Assert.Equal(72D, end.X - TextFrameLeft, 1);
        }

        [Fact]
        public void PowerPointSlide_MovesATabThatDoesNotFitToTheNextLineWithItsWord() {
            IReadOnlyList<PowerPointTextSpanInfo> spans = ReadTextFrame("A\tBBBBBB", box => box.Width = OfficeLength.Points(90D));

            PowerPointTextSpanInfo first = spans.Single(span => span.Text.Trim() == "A"), moved = spans.Single(span => span.Text.Contains("BB"));
            Assert.True(moved.Y < first.Y - 5D);
        }

        // Measured in PowerPoint. Stacked letters take the same step each, and East Asian letters in vertical text their own size.
        [Theory]
        [InlineData(OfficeDrawingTextDirection.EastAsianVertical, "\u65E5\u672C", 11D, false)]
        [InlineData(OfficeDrawingTextDirection.MongolianVertical, "\u65E5\u672C", 11D, true)]
        [InlineData(OfficeDrawingTextDirection.WordArtVertical, "AB", 14.3D, true)]
        [InlineData(OfficeDrawingTextDirection.WordArtVerticalRightToLeft, "AB", 14.3D, false)]
        [InlineData(OfficeDrawingTextDirection.WordArtVertical, "AB", 9.3D, true, true)]
        public void PowerPointSlide_SetsUprightLettersBelowEachOther(OfficeDrawingTextDirection direction, string text, double step, bool leftToRight, bool raised = false) {
            IReadOnlyList<PowerPointTextSpanInfo> spans = ReadTextFrame(text, box => {
                box.TextDirection = direction;
                if (raised) box.Paragraphs[0].Runs[0].Element.GetOrPrependChild(OfficeXmlNamespaces.DrawingML, "rPr").SetAttribute("baseline", "30000");
                box.AddParagraph(text.Substring(0, 1)).Runs[0].FontSize = OfficeLength.Points(11D);
            });

            Assert.Equal(3, spans.Count);
            Assert.All(spans, span => Assert.Equal(0D, span.RotationDegrees, 3));
            Assert.Equal(step, spans[0].Y - spans[1].Y, 1);
            Assert.Equal(spans[0].X + spans[0].Advance / 2D, spans[1].X + spans[1].Advance / 2D, 1);
            if (!raised) Assert.Equal(spans[0].Y, spans[2].Y, 1);
            Assert.Equal(leftToRight, spans[2].X > spans[0].X);
            Assert.InRange(spans[0].X, leftToRight ? TextFrameLeft : TextFrameLeft + TextFrameWidth - 20D, leftToRight ? TextFrameLeft + 20D : TextFrameLeft + TextFrameWidth);
        }

        [Theory]
        [InlineData(null, true)]
        [InlineData("0", false)]
        public void PowerPointSlide_HangsAJapaneseCommaOverTheEndOfALineUnlessTurnedOff(string? hangingPunctuation, bool hangs) {
            // The widths of the letters depend on the fonts at hand, so the frame is made for the letters before the comma.
            double letters = Read(200D).Max(span => span.X + span.Advance) - TextFrameLeft, width = letters * 4.5D / 5D;

            Assert.Equal(hangs ? 1 : 2, ReadLines(Read(width)).Count);

            IReadOnlyList<PowerPointTextSpanInfo> Read(double frame) => ReadTextFrame("\u65E5\u672C\u8A9E\u6587\u3001", box => {
                box.Width = OfficeLength.Points(frame);
                box.Paragraphs[0].Runs[0].Language = "ja-JP";
                if (hangingPunctuation != null) box.Paragraphs[0].Element.GetOrPrependChild(OfficeXmlNamespaces.DrawingML, "pPr").SetAttribute("hangingPunct", hangingPunctuation);
            });
        }

        private const double SlideHeight = 160D;

        private static IReadOnlyList<PowerPointTextSpanInfo> ReadTextFrame(string text, Action<PowerPointTextBox> configure, bool overflows = false) {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeLength.Points(280D), OfficeLength.Points(SlideHeight));
            PowerPointTextBox box = presentation.AddSlide().AddTextBox(text, OfficeLength.Points(TextFrameLeft), OfficeLength.Points(TextFrameTop),
                OfficeLength.Points(TextFrameWidth), OfficeLength.Points(TextFrameHeight));
            box.TextMargins(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero);
            box.FontSize = OfficeLength.Points(11D);
            configure(box);
            PowerPointSlideVisualInfo snapshot = presentation.Slides[0].CreateVisualSnapshot();
            AssertNoUnexpectedDiagnostics(snapshot.Diagnostics.Where(diagnostic => !overflows || diagnostic.Code != "powerpoint-text-overflow"));
            return snapshot.TextSpans;
        }
    }
}
