using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    /// <summary>A box that is taller than its content fills the page before it continues on the next one.</summary>
    [Theory]
    [InlineData("min-height:200px")]
    [InlineData("height:200px")]
    [InlineData("min-height:180px;padding:10px 0")]
    [InlineData("display:flex;min-height:200px")]
    [InlineData("display:flex;height:200px;align-items:flex-start")]
    [InlineData("display:flex;flex-direction:column;min-height:200px")]
    [InlineData("display:grid;min-height:200px")]
    [InlineData("height:500px")]
    public void HtmlTallBox_EmptyHeightContinuesOnTheNextPage(string style) {
        double height = style == "height:500px" ? 500D : 200D;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(
            "<!DOCTYPE html><style>body{margin:0;font:10px/10px Arial}p{margin:0}</style><div style='height:100px'></div>"
            + "<div style='" + style + "'><p>inside</p></div><p>after</p>"), new HtmlRenderOptions {
                Mode = HtmlRenderMode.Paged,
                PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(300D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(220D / HtmlRenderOptions.CssPixelsPerInch)),
                HonorCssPageRules = false,
                Margins = HtmlRenderMargins.All(0D)
            });

        (int Page, double Y) Find(string text) => rendered.Pages.SelectMany((page, index) => page.Visuals.OfType<HtmlRenderText>()
            .Where(visual => visual.Text == text).Select(visual => (index, visual.Y))).Single();
        Assert.Equal(0, Find("inside").Page);
        (int page, double y) = Find("after");
        Assert.Equal(100D + height, page * 220D + y, 0);
    }

    /// <summary>Pages divide a box first and transform each part in its own place, so no line leaves its page.</summary>
    [Theory]
    [InlineData("<div style='transform:rotate(180deg)'>{0}</div>")]
    [InlineData("<div style='transform:scale(.5)'>{0}</div>")]
    [InlineData("<div style='transform:skewX(10deg)'>{0}</div>")]
    [InlineData("<div style='transform:translateY(15px)'>{0}</div>")]
    [InlineData("<div style='transform:skewX(1deg) translateY(50px);transform-origin:0 0'>{0}</div>")]
    [InlineData("<div style='transform-style:preserve-3d;transform:translate3d(0,20%,0)'>{0}</div>")]
    [InlineData("<div style='transform:perspective(500px) rotateX(180deg)'>{0}</div>")]
    [InlineData("<div style='transform:rotate(180deg)'><div style='transform:scaleY(-1)'>{0}</div></div>")]
    [InlineData("<div style='display:flex'><div style='transform:rotate(180deg)'>{0}</div></div>")]
    public void HtmlTallBox_TransformKeepsEveryLineOnAPage(string box) {
        IReadOnlyList<(string Text, OfficePoint Middle)>[] pages = RenderTransformedLines(box);
        IEnumerable<string> shown = pages.SelectMany(page => page).Where(line => line.Middle.X > 0D && line.Middle.X < 300D
            && line.Middle.Y > 0D && line.Middle.Y < 240D).Select(line => line.Text);
        Assert.Equal(TransformedLines, shown.OrderBy(line => int.Parse(line.Substring(4))));
        Assert.Equal(3, pages.Length);
    }

    [Fact]
    public void HtmlTallBox_RelativeOffsetMovesTransformedPartsWithoutSkewingThemFurther() {
        const string box = "<div style='position:relative;top:TOPpx;transform:skewX(10deg);transform-origin:0 0'>{0}</div>";
        // A line that the offset moves onto a page edge is painted on both pages.
        (string, double)[] Positions(string top) => RenderTransformedLines(box.Replace("TOP", top)).SelectMany(page => page)
            .Select(line => (line.Text, Math.Round(line.Middle.X, 2))).Distinct().OrderBy(line => int.Parse(line.Text.Substring(4))).ToArray();
        (string, double)[] plain = Positions("0");
        Assert.Equal(45, plain.Length);
        Assert.Equal(plain, Positions("50"));
    }

    private static readonly string[] TransformedLines = Enumerable.Range(1, 45).Select(index => "line" + index).ToArray();

    private static IReadOnlyList<(string Text, OfficePoint Middle)>[] RenderTransformedLines(string box) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(
            "<!DOCTYPE html><style>body{margin:0;font:10px/10px Arial}p{margin:0}</style>"
            + string.Format(box, string.Concat(TransformedLines.Select(line => "<p>" + line + "</p>")))), new HtmlRenderOptions {
                Mode = HtmlRenderMode.Paged,
                PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(300D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(240D / HtmlRenderOptions.CssPixelsPerInch)),
                HonorCssPageRules = false,
                Margins = HtmlRenderMargins.All(20D)
            });

        return rendered.Pages.Select(page => {
            var lines = new List<(string, OfficePoint)>();
            Collect(page.Visuals, OfficeTransform.Identity, lines);
            return (IReadOnlyList<(string, OfficePoint)>)lines;
        }).ToArray();

        static void Collect(IEnumerable<HtmlRenderVisual> visuals, OfficeTransform transform, List<(string, OfficePoint)> lines) {
            foreach (HtmlRenderVisual visual in visuals) {
                if (visual is HtmlRenderText text) {
                    lines.Add((text.Text, transform.TransformPoint(new OfficePoint(text.X + 10D, text.Y + text.Height / 2D))));
                } else if (visual.PaintChildren is { } children) {
                    Collect(children, visual is HtmlRenderEffectGroup effect ? effect.Transform.Then(transform) : transform, lines);
                }
            }
        }
    }
}
