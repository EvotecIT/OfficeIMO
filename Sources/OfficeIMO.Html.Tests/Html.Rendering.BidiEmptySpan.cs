using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlBidiEmptySpanTests {
    [Theory]
    [InlineData("<span dir=auto>1;234;56א;</span>")]
    [InlineData("<span dir=auto>1;234<span></span>;56א;</span>")]
    [InlineData("<span style='unicode-bidi:bidi-override'>;א56;234;1</span>")]
    public void IsolatedNumbersAndPunctuationKeepTheirVisualOrder(string line) {
        var rendered = HtmlRenderTestDriver.Render(line + "<br>" + line);
        var text = Text(rendered.Pages[0].Scene).GroupBy(run => run.Y).OrderBy(group => group.Key);
        Assert.Equal(new[] { ";א56;234;1", ";א56;234;1" },
            text.Select(group => string.Concat(group.OrderBy(run => run.X).Select(run => run.Text))));
    }

    private static IEnumerable<HtmlRenderText> Text(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (var visual in visuals) {
            if (visual is HtmlRenderText text) yield return text;
            if (visual is HtmlRenderLogicalTextGroup group)
                foreach (var run in Text(group.Visuals)) yield return run;
        }
    }
}
