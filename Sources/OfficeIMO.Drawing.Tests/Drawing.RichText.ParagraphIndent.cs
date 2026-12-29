using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public class DrawingRichTextParagraphIndentTests {
    [Fact]
    public void NamedIndentAndKerningLeaveTheSourceRunUnchanged() {
        var indent = OfficeTextParagraphIndent.FirstLine(12);
        var original = new OfficeRichTextRun("First", OfficeLength.Points(11), OfficeColor.Black, paragraphIndent: indent);
        var kerned = original.WithAutomaticPairKerningThreshold(threshold: 9.5);

        Assert.Null(original.AutomaticPairKerningThreshold);
        Assert.Equal(9.5, kerned.AutomaticPairKerningThreshold);
        Assert.Equal(indent, kerned.ParagraphIndent);
        Assert.Equal(OfficeTextBaseline.Normal, kerned.Baseline);
    }

    [Fact]
    public void IndentationOnTheRunAfterAHardBreakAppliesToThatParagraph() {
        var runs = new[] {
            new OfficeRichTextRun("Plain\n", OfficeLength.Points(12D), OfficeColor.Black),
            new OfficeRichTextRun("Indented content", OfficeLength.Points(12D), OfficeColor.Black)
                .WithParagraphIndent(new OfficeTextParagraphIndent(24D, 36D))
        };
        OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutRichTextBlock(runs,
            90D, 120D, 1.2D, (value, size, _) => (value?.Length ?? 0) * size * 0.5D, wrap: true);

        Assert.Equal(0D, layout.Lines[0].OffsetX);
        Assert.Equal(24D, layout.Lines[1].OffsetX);
        Assert.Equal(36D, layout.Lines[2].OffsetX);
    }

    [Theory]
    [InlineData(500D, 30, 450D)] // room for the rounded lines
    [InlineData(432D, 30, 432D)] // only the rounding is too much
    [InlineData(431D, 28, 420D)] // too small for all lines
    public void LinesOfAFixedFrameEndInsideIt(double frame, int shown, double height) {
        string text = string.Join("\n", Enumerable.Repeat("x", 30));
        OfficeRichTextBlockLayout rich = OfficeTextLayoutEngine.LayoutRichTextBlock(
            new[] { new OfficeRichTextRun(text, OfficeLength.Points(12D), OfficeColor.Black) },
            90D, frame, 1.2D, (value, size, _) => (value?.Length ?? 0) * size * 0.5D, wrap: true);
        OfficeTextBlockLayout plain = OfficeTextLayoutEngine.LayoutTextBlock(text, 12D, 90D, frame, 1.2D, 12D,
            (value, size) => (value?.Length ?? 0) * size * 0.5D, wrap: true, forceSingleLine: false, shrinkToFit: false, OfficeTextOverflowBehavior.Clip);

        Assert.Equal((shown, shown < 30), (rich.Lines.Count, rich.Clipped));
        Assert.Equal((shown, shown < 30), (plain.Lines.Count, plain.Clipped));
        Assert.Equal(height, rich.Height, 6);
        Assert.Equal(height, plain.Height, 6);
        Assert.Equal(height, rich.Lines.Sum(line => line.LineHeight), 6);
        Assert.Equal(height, plain.Lines.Count * plain.LineHeight, 6);
    }

    [Fact]
    public void UnwrappedShrinkToFitIncludesAndScalesParagraphIndentation() {
        var runs = new[] {
            new OfficeRichTextRun("123456789", OfficeLength.Points(10D), OfficeColor.Black)
                .WithParagraphIndent(OfficeTextParagraphIndent.FirstLine(20D))
        };
        OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutRichTextBlock(runs,
            100D, 30D, 1.2D, (value, size, _) => (value?.Length ?? 0) * size,
            wrap: false, shrinkToFit: true, minimumFontSize: 1D, overflowBehavior: OfficeTextOverflowBehavior.Clip);

        OfficeRichTextLine line = Assert.Single(layout.Lines);
        Assert.InRange(line.OffsetX, 18D, 18.3D);
        Assert.InRange(Assert.Single(line.Segments).FontSize, 9D, 9.2D);
        Assert.InRange(layout.Width, 99.9D, 100.01D);
        Assert.False(layout.Clipped);
    }

    [Fact]
    public void MixedParagraphIndentsSurviveDrawingCloneAndLayout() {
        var runs = new[] {
            new OfficeRichTextRun("Plain\n", OfficeLength.Points(12D), OfficeColor.Black),
            new OfficeRichTextRun("\n", OfficeLength.Points(12D), OfficeColor.Black).WithParagraphIndent(new OfficeTextParagraphIndent(24D, 36D)),
            new OfficeRichTextRun("Marker wrapped content\n", OfficeLength.Points(12D), OfficeColor.Black),
            new OfficeRichTextRun("\n", OfficeLength.Points(12D), OfficeColor.Black).WithParagraphIndent(new OfficeTextParagraphIndent(48D, 48D)),
            new OfficeRichTextRun("Markerless", OfficeLength.Points(12D), OfficeColor.Black)
        };
        OfficeDrawingRichText text = new OfficeDrawingRichText(runs, 0D, 0D, 180D, 140D).Clone();
        OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutRichTextBlock(text.Runs,
            110D, 140D, 1.2D, (value, size, _) => (value?.Length ?? 0) * size * 0.5D, wrap: true);

        Assert.Contains(layout.Lines, line => line.OffsetX == 0D &&
            line.Segments.Any(segment => segment.Text.Contains("Plain", StringComparison.Ordinal)));
        Assert.Contains(layout.Lines, line => line.OffsetX == 24D &&
            line.Segments.Any(segment => segment.Text.Contains("Marker", StringComparison.Ordinal)));
        Assert.Contains(layout.Lines, line => line.OffsetX == 48D &&
            line.Segments.Any(segment => segment.Text.Contains("Markerless", StringComparison.Ordinal)));
    }
}
