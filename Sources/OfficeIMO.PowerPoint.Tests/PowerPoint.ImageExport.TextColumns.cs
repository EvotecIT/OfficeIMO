using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {
        private const double TextFrameLeft = 40D, TextFrameTop = 30D, TextFrameWidth = 200D, TextFrameHeight = 100D;

        [Fact]
        public void PowerPointSlide_EndsLinesInsideWordsWhereAReaderExpectsIt() {
            var endings = new HashSet<string>(StringComparer.Ordinal);
            for (double width = 40D; width <= 200D; width += 5D) {
                endings.UnionWith(Lines("A Round-trip", width));
                foreach (string line in Lines("\u65E5\u672C\u8A9E\u3001\u65E5\u672C\u8A9E\u3001\u65E5\u672C\u8A9E", width))
                    Assert.False(line.StartsWith("\u3001", StringComparison.Ordinal));
            }
            Assert.Contains("A Round-", endings);

            static IReadOnlyList<string> Lines(string text, double width) => ReadTextFrame(text, box => box.Width = OfficeLength.Points(width))
                .GroupBy(span => Math.Round(span.Y, 2)).Select(line => string.Join(" ", line.OrderBy(span => span.X).Select(span => span.Text))
                    .Replace("- ", "-")).ToList();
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
