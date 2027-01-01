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
            Assert.False(StartsWithComma("ja-JP"));
            Assert.True(StartsWithComma("en-US"));

            static bool StartsWithComma(string language) {
                bool found = false;
                for (double width = 40D; width <= 140D; width += 5D) {
                    found |= ReadLines(ReadTextFrame("\u65E5\u672C\u8A9E\u3001\u65E5\u672C\u8A9E\u3001\u65E5\u672C\u8A9E", box => {
                        box.Width = OfficeLength.Points(width);
                        box.Paragraphs[0].Runs[0].Language = language;
                    })).Any(line => line.StartsWith("\u3001", StringComparison.Ordinal));
                }
                return found;
            }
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

        private const double SlideHeight = 160D;

        private static IReadOnlyList<PowerPointTextSpanInfo> ReadTextFrame(string text, Action<PowerPointTextBox> configure) {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeLength.Points(280D), OfficeLength.Points(SlideHeight));
            PowerPointTextBox box = presentation.AddSlide().AddTextBox(text, OfficeLength.Points(TextFrameLeft), OfficeLength.Points(TextFrameTop),
                OfficeLength.Points(TextFrameWidth), OfficeLength.Points(TextFrameHeight));
            box.TextMargins(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero);
            box.FontSize = OfficeLength.Points(11D);
            configure(box);
            PowerPointSlideVisualInfo snapshot = presentation.Slides[0].CreateVisualSnapshot();
            AssertNoUnexpectedDiagnostics(snapshot.Diagnostics);
            return snapshot.TextSpans;
        }
    }
}
