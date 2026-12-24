using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingRichTextFlowTests {
    private static double Measure(string? value, double size, string? family, OfficeFontStyle style) => (value?.Length ?? 0) * size / 2;
    private static string Text(IReadOnlyList<OfficeRichTextParagraph> paragraphs) => string.Join("\n",
        paragraphs.Select(paragraph => string.Concat(paragraph.Runs.Select(run => run.Text))));

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RegionEndDropsAfterSpacingWithoutMutatingSourceOrInternalParagraphGaps(bool sameRegion) {
        var paragraphs = new[] {
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("A", OfficeLength.Points(10), OfficeColor.Black) },
                margins: new OfficeTextPadding(0, 2, 0, 6)),
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("B", OfficeLength.Points(10), OfficeColor.Red) },
                margins: new OfficeTextPadding(0, 3, 0, 9))
        };
        var flow = new OfficeRichTextFlow(paragraphs, _ => { });
        IReadOnlyList<OfficeRichTextParagraph> first = flow.Take(100, sameRegion ? 100 : 20, Measure, default);
        Assert.Equal(sameRegion ? "A\nB" : "A", Text(first));
        Assert.Equal(0, first[first.Count - 1].Margins.Bottom);
        Assert.Equal(sameRegion ? 35 : 14, OfficeDrawingTextLayout.CreateParagraphs(first, 100, 100, Measure).Height);
        if (sameRegion) Assert.Equal(6, first[0].Margins.Bottom);
        else {
            Assert.True(flow.HasRemaining);
            IReadOnlyList<OfficeRichTextParagraph> second = flow.Take(100, 100, Measure, default);
            Assert.Equal("B", Text(second)); Assert.Equal(0, Assert.Single(second).Margins.Bottom);
            Assert.Equal(15, OfficeDrawingTextLayout.CreateParagraphs(second, 100, 100, Measure).Height);
        }
        Assert.False(flow.HasRemaining); Assert.Equal(3, flow.CharacterPosition);
        Assert.Equal(6, paragraphs[0].Margins.Bottom); Assert.Equal(9, paragraphs[1].Margins.Bottom);
    }

    [Theory]
    [InlineData(30, false)]
    [InlineData(43, false)]
    [InlineData(44, true)]
    public void ParagraphAfterSpacingCountsBeforeAssigningTheFollowingParagraph(double regionHeight, bool bothFit) {
        var paragraphs = new[] {
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("A", OfficeLength.Points(10), OfficeColor.Black) },
                margins: new OfficeTextPadding(0, 0, 0, 20)),
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("B", OfficeLength.Points(10), OfficeColor.Red) })
        };
        var flow = new OfficeRichTextFlow(paragraphs, _ => { });
        IReadOnlyList<OfficeRichTextParagraph> first = flow.Take(100, regionHeight, Measure, default);
        Assert.Equal(bothFit ? "A\nB" : "A", Text(first));
        Assert.Equal(!bothFit, flow.HasRemaining); Assert.Equal(bothFit ? 3 : 2, flow.CharacterPosition);
        Assert.Equal(bothFit ? 44 : 12, OfficeDrawingTextLayout.CreateParagraphs(first, 100, regionHeight, Measure).Height);
        if (!bothFit) {
            IReadOnlyList<OfficeRichTextParagraph> second = flow.Take(100, 30, Measure, default);
            Assert.Equal("B", Text(second)); Assert.False(flow.HasRemaining); Assert.Equal(3, flow.CharacterPosition);
        }
        Assert.Equal(20, paragraphs[0].Margins.Bottom);
    }

    [Fact]
    public void ContinuationUsesCompleteWrappedLinesAndKeepsSourceWhitespaceAndStyles() {
        var paragraph = new OfficeRichTextParagraph(new[] {
            new OfficeRichTextRun("alpha beta ", OfficeLength.Points(10), OfficeColor.Black),
            new OfficeRichTextRun("gamma delta", OfficeLength.Points(10), OfficeColor.Red, bold: true)
        });
        int measured = 0;
        var flow = new OfficeRichTextFlow(new[] { paragraph }, characters => measured += characters);
        var first = flow.Take(50, 12, Measure, default);
        Assert.Equal("alpha beta ", Text(first)); Assert.Equal(11, flow.CharacterPosition); Assert.True(flow.HasRemaining);
        var second = flow.Take(55, 12, Measure, default);
        Assert.Equal("gamma delta", Text(second)); Assert.Equal(22, flow.CharacterPosition); Assert.False(flow.HasRemaining);
        Assert.True(Assert.Single(second[0].Runs).Bold); Assert.Equal(OfficeColor.Red, second[0].Runs[0].Color);
        Assert.Equal(33, measured);
    }

    [Fact]
    public void RunsWithoutTextCountAsMeasuringWorkInEveryRegion() {
        var paragraph = new OfficeRichTextParagraph(Enumerable.Range(0, 100)
            .Select(_ => new OfficeRichTextRun(string.Empty, OfficeLength.Points(10), OfficeColor.Black)).ToArray());
        int measured = 0;
        var flow = new OfficeRichTextFlow(new[] { paragraph }, work => measured += work);
        for (int region = 0; region < 3; region++) flow.Take(50, 1, Measure, default);
        Assert.True(flow.HasRemaining);
        Assert.Equal(300, measured);
    }

    [Fact]
    public void ContinuationDoesNotRepeatParagraphIndentLabelOrSpaceBefore() {
        var paragraph = new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("one two three four", OfficeLength.Points(10), OfficeColor.Black) },
            OfficeTextParagraphLabel.InBox(new OfficeRichTextRun("•", OfficeLength.Points(10), OfficeColor.Black), 0, 5, minimumDistance: 3),
            margins: new OfficeTextPadding(0, 2, 0, 4), indent: new OfficeTextParagraphIndent(5, 0));
        var flow = new OfficeRichTextFlow(new[] { paragraph }, _ => { });
        var first = flow.Take(50, 14, Measure, default);
        Assert.NotNull(Assert.Single(first).Label); Assert.True(flow.HasRemaining);
        var second = flow.Take(100, 40, Measure, default);
        OfficeRichTextParagraph tail = Assert.Single(second);
        Assert.Null(tail.Label); Assert.Equal(0, tail.Indent.FirstLineOffset); Assert.Equal(0, tail.Margins.Top);
        Assert.Equal(0, tail.Margins.Bottom); Assert.Equal(4, paragraph.Margins.Bottom); Assert.False(flow.HasRemaining);
    }

    [Fact]
    public void SourceEndpointsSurviveTabsHardBreaksAndGraphemeSplitting() {
        const string source = "a\tb\r\nCafé\u0301🐈xxxxxxxx";
        var flow = new OfficeRichTextFlow(new[] { new OfficeRichTextParagraph(new[] { new OfficeRichTextRun(source, OfficeLength.Points(10), OfficeColor.Black) }) }, _ => { });
        string recovered = string.Empty;
        for (int region = 0; region < 20 && flow.HasRemaining; region++) {
            var slice = flow.Take(30, 12, Measure, default);
            string text = Text(slice);
            Assert.NotEmpty(text);
            Assert.False(char.IsLowSurrogate(text[0])); Assert.False(char.IsHighSurrogate(text[text.Length - 1]));
            recovered += text;
        }
        Assert.Equal(source, recovered); Assert.Equal(source.Length, flow.CharacterPosition); Assert.False(flow.HasRemaining);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SplitCrLfConsumesOneLineAndBothSourceCharactersAcrossRegions(bool includeEmptyRun) {
        var runs = new List<OfficeRichTextRun> { new("A\r", OfficeLength.Points(10), OfficeColor.Black) };
        if (includeEmptyRun) runs.Add(new OfficeRichTextRun(string.Empty, OfficeLength.Points(10), OfficeColor.Black));
        runs.Add(new OfficeRichTextRun("\nB", OfficeLength.Points(10), OfficeColor.Red, bold: true));
        var paragraph = new OfficeRichTextParagraph(runs);
        OfficeRichTextBlockLayout layout = OfficeDrawingTextLayout.CreateParagraphs(new[] { paragraph }, 100, 100, Measure);
        Assert.Equal(2, layout.Lines.Count);

        var flow = new OfficeRichTextFlow(new[] { paragraph }, _ => { });
        Assert.Equal("A\r\n", Text(flow.Take(100, 12, Measure, default)));
        Assert.Equal(3, flow.CharacterPosition);
        IReadOnlyList<OfficeRichTextParagraph> second = flow.Take(100, 12, Measure, default);
        Assert.Equal("B", Text(second));
        OfficeRichTextRun tail = Assert.Single(Assert.Single(second).Runs);
        Assert.True(tail.Bold); Assert.Equal(OfficeColor.Red, tail.Color);
        Assert.Equal(4, flow.CharacterPosition); Assert.False(flow.HasRemaining);
    }

    [Fact]
    public void SplitTerminalCrLfRetainsOnePendingEmptyLineAndItsHeight() {
        var paragraphs = new[] {
            new OfficeRichTextParagraph(new[] {
                new OfficeRichTextRun("A\r", OfficeLength.Points(10), OfficeColor.Black),
                new OfficeRichTextRun("\n", OfficeLength.Points(20), OfficeColor.Red)
            }),
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("B", OfficeLength.Points(10), OfficeColor.Black) })
        };
        var flow = new OfficeRichTextFlow(paragraphs, _ => { });
        Assert.Equal("A\r\n", Text(flow.Take(100, 12, Measure, default)));
        Assert.Equal(3, flow.CharacterPosition);
        Assert.Empty(flow.Take(100, 12, Measure, default));
        Assert.Equal(3, flow.CharacterPosition);
        IReadOnlyList<OfficeRichTextParagraph> blank = flow.Take(100, 24, Measure, default);
        Assert.Equal(string.Empty, Text(blank)); Assert.Single(blank);
        Assert.Equal(24, Assert.Single(OfficeDrawingTextLayout.CreateParagraphs(blank, 100, 24, Measure).Lines).LineHeight);
        Assert.Equal(4, flow.CharacterPosition);
        Assert.Equal("B", Text(flow.Take(100, 12, Measure, default))); Assert.False(flow.HasRemaining);
    }

    [Fact]
    public void EmptyParagraphsConsumeLinesAndUnusableRegionsDoNotConsumeText() {
        var paragraphs = new[] {
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun(string.Empty, OfficeLength.Points(10), OfficeColor.Black) }),
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("last", OfficeLength.Points(10), OfficeColor.Black) })
        };
        var flow = new OfficeRichTextFlow(paragraphs, _ => { });
        Assert.Empty(flow.Take(40, 1, Measure, default)); Assert.Equal(0, flow.CharacterPosition);
        Assert.Single(flow.Take(40, 12, Measure, default)); Assert.Equal(1, flow.CharacterPosition);
        Assert.Equal("last", Text(flow.Take(40, 12, Measure, default))); Assert.Equal(5, flow.CharacterPosition);
        Assert.False(flow.HasRemaining);
    }

    [Fact]
    public void FlowHonorsCallerCancellationAndMeasurementBudgetBeforeLayout() {
        var paragraph = new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("remaining", OfficeLength.Points(10), OfficeColor.Black) });
        var flow = new OfficeRichTextFlow(new[] { paragraph }, _ => throw new InvalidOperationException("work limit"));
        Assert.Throws<InvalidOperationException>(() => flow.Take(40, 20, Measure, default)); Assert.Equal(0, flow.CharacterPosition);
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        Assert.Throws<OperationCanceledException>(() => flow.Take(40, 20, Measure, cancelled.Token));
    }

    [Fact]
    public void JustifiedParagraphContinuesAtTheRegionEdgeIncludingDrawingCopies() {
        var paragraph = new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("one two three four", OfficeLength.Points(10), OfficeColor.Black) }, OfficeAlignment.Justify);
        var flow = new OfficeRichTextFlow(new[] { paragraph }, _ => { });
        var drawing = new OfficeDrawing(50, 12).AddRichTextParagraphs(flow.Take(50, 12, Measure, default), 0, 0, 50, 12);
        OfficeDrawing tinted = drawing.Clone(); tinted.ApplyColorTint(OfficeColor.Red);
        foreach (OfficeDrawing copy in new[] { drawing, drawing.Clone(), tinted }) {
            var text = Assert.IsType<OfficeDrawingRichText>(Assert.Single(copy.Elements));
            OfficeRichTextBlockLayout layout = OfficeDrawingTextLayout.Create(text, 50, 12, Measure);
            Assert.Equal(50, Assert.Single(layout.Lines).Width, 6);
        }
    }

    [Fact]
    public void FlowKeepsOversizedGlyphForANextRegionThatCanContainIt() {
        var paragraph = new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("W", OfficeLength.Points(10), OfficeColor.Black) });
        var flow = new OfficeRichTextFlow(new[] { paragraph }, _ => { });
        Assert.Empty(flow.Take(2, 12, Measure, default)); Assert.Equal(0, flow.CharacterPosition); Assert.True(flow.HasRemaining);
        Assert.Equal("W", Text(flow.Take(10, 12, Measure, default))); Assert.False(flow.HasRemaining);
    }

    [Theory]
    [InlineData("\n")]
    [InlineData("\r")]
    [InlineData("\r\n")]
    public void TerminalHardBreakKeepsItsPendingEmptyLineAcrossRegions(string breakText) {
        var paragraphs = new[] {
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("A" + breakText, OfficeLength.Points(10), OfficeColor.Black) }),
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("B", OfficeLength.Points(10), OfficeColor.Black) })
        };
        var flow = new OfficeRichTextFlow(paragraphs, _ => { });
        Assert.Equal("A" + breakText, Text(flow.Take(100, 12, Measure, default)));
        Assert.Equal(1 + breakText.Length, flow.CharacterPosition); Assert.True(flow.HasRemaining);
        Assert.Equal(string.Empty, Text(flow.Take(100, 12, Measure, default)));
        Assert.Equal(2 + breakText.Length, flow.CharacterPosition); Assert.True(flow.HasRemaining);
        Assert.Equal("B", Text(flow.Take(100, 12, Measure, default))); Assert.False(flow.HasRemaining);
    }

    [Theory]
    [InlineData(10, 20, 12)]
    [InlineData(20, 10, 24)]
    public void PendingEmptyLineRetainsTheOriginalMixedRunHeight(double firstSize, double breakSize, double firstHeight) {
        var paragraphs = new[] {
            new OfficeRichTextParagraph(new[] {
                new OfficeRichTextRun("A", OfficeLength.Points(firstSize), OfficeColor.Black),
                new OfficeRichTextRun("\n", OfficeLength.Points(breakSize), OfficeColor.Black)
            }),
            new OfficeRichTextParagraph(new[] { new OfficeRichTextRun("B", OfficeLength.Points(10), OfficeColor.Black) })
        };
        var flow = new OfficeRichTextFlow(paragraphs, _ => { });
        Assert.Equal("A\n", Text(flow.Take(100, firstHeight, Measure, default)));
        Assert.Equal(2, flow.CharacterPosition);
        Assert.Empty(flow.Take(100, 12, Measure, default));
        Assert.Equal(2, flow.CharacterPosition); Assert.True(flow.HasRemaining);
        IReadOnlyList<OfficeRichTextParagraph> blank = flow.Take(100, 24, Measure, default);
        Assert.Equal(string.Empty, Text(blank)); Assert.Single(blank);
        OfficeRichTextBlockLayout layout = OfficeDrawingTextLayout.CreateParagraphs(blank, 100, 24, Measure);
        Assert.Equal(24, Assert.Single(layout.Lines).LineHeight);
        Assert.Equal(3, flow.CharacterPosition);
        Assert.Equal("B", Text(flow.Take(100, 12, Measure, default))); Assert.False(flow.HasRemaining);
    }
}
