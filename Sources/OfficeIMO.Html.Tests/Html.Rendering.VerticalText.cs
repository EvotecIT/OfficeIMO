using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlVerticalTextTests {
    public static TheoryData<string, string> Containers() {
        var data = new TheoryData<string, string>();
        foreach (string mode in new[] { "vertical-rl", "vertical-lr", "sideways-rl", "sideways-lr" }) {
            data.Add(mode, "<div style='display:flex'>{0}<p>after</p></div>");
            data.Add(mode, "<div style='display:grid;grid-template-columns:auto 1fr'>{0}<p>after</p></div>");
            data.Add(mode, "<div style='float:left'>{0}</div>");
            data.Add(mode, "<table><tr><td>{0}</td><td>after</td></tr></table>");
            data.Add(mode, "before <div style='display:inline-block'>{0}</div> after");
            data.Add(mode, "{0}");
        }
        return data;
    }

    [Theory]
    [MemberData(nameof(Containers))]
    public void HtmlRender_ParagraphsOfAVerticalBoxStandBesideEachOtherInsideTheBox(string mode, string container) {
        string box = "<div id='box' style='writing-mode:" + mode + ";height:120px;background:red'>"
            + "<p style='margin:8px'>Alpha</p><p style='margin:8px'>Beta</p></div>";
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(string.Format(container, box)));
        List<Painted> painted = Paint(rendered);
        OfficeRectangle bounds = Assert.Single(painted, item => item.Visual is HtmlRenderShape { Source: "div#box" } shape
            && shape.Shape.FillColor == OfficeColor.Red).Bounds;
        OfficeRectangle alpha = TextBounds(painted, "Alpha"), beta = TextBounds(painted, "Beta");

        foreach (OfficeRectangle text in new[] { alpha, beta }) {
            Assert.InRange(text.Left, bounds.Left - 0.5D, bounds.Right);
            Assert.InRange(text.Right, bounds.Left, bounds.Right + 0.5D);
            Assert.InRange(text.Top, bounds.Top - 0.5D, bounds.Bottom);
            Assert.InRange(text.Bottom, bounds.Top, bounds.Bottom + 0.5D);
        }
        Assert.True(mode.EndsWith("rl", StringComparison.Ordinal) ? beta.Right <= alpha.Left : alpha.Right <= beta.Left);
        // Two lines and three margins, not the width of the horizontal text or of the page.
        Assert.InRange(bounds.Width, 40D, 80D);
        Assert.Equal(120D, bounds.Height, 1);
    }

    [Fact]
    public void HtmlRender_UprightLettersStandBelowEachOther() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='writing-mode:vertical-rl;text-orientation:upright;font-size:20px'>UPRIGHT</div>"));
        OfficeRectangle[] letters = Paint(rendered).Where(item => item.Visual is HtmlRenderText).Select(item => item.Bounds).ToArray();

        Assert.Equal(7, letters.Length);
        for (int index = 1; index < letters.Length; index++) {
            double step = (letters[index].Top + letters[index].Bottom - letters[index - 1].Top - letters[index - 1].Bottom) / 2D;
            Assert.InRange(step, 18D, 30D);
        }
    }

    [Theory]
    [InlineData("", 1)]
    [InlineData("transform:rotate(180deg)", -1)]
    public void HtmlRender_VerticalHeaderCellTurnsItsText(string transform, int direction) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<table><tr><th style='writing-mode:vertical-rl;" + transform + "'>AB</th></tr><tr><td>1</td></tr></table>"));
        List<Painted> painted = Paint(rendered);
        OfficeRectangle first = TextBounds(painted, "A"), second = TextBounds(painted, "B");

        Assert.Equal(direction, Math.Sign(second.Top - first.Top));
        Assert.Equal(first.Left, second.Left, 1);
    }

    [Theory]
    [InlineData("20px", true)]
    [InlineData("auto", false)]
    public void HtmlRender_VerticalTextBesideThePageIsReported(string width, bool reported) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='writing-mode:vertical-rl;height:60px;width:" + width + "'><p>One</p><p>Two</p><p>Three</p><p>Four</p><p>Five</p></div>"),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(reported, rendered.Diagnostics.Any(diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.TextInkOutsideCanvas));
    }

    private static OfficeRectangle TextBounds(IEnumerable<Painted> painted, string word) {
        OfficeRectangle[] parts = painted.Where(item => item.Visual is HtmlRenderText text
            && item.Word.Contains(word) && word.Contains(text.Text)).Select(item => item.Bounds).ToArray();
        Assert.NotEmpty(parts);
        return new OfficeRectangle(parts.Min(part => part.Left), parts.Min(part => part.Top),
            parts.Max(part => part.Right), parts.Max(part => part.Bottom));
    }

    private static List<Painted> Paint(HtmlRenderDocument document) {
        var result = new List<Painted>();
        Visit(document.Pages[0].Scene, OfficeTransform.Identity, string.Empty);
        return result;

        void Visit(IReadOnlyList<HtmlRenderVisual> visuals, OfficeTransform transform, string word) {
            foreach (HtmlRenderVisual visual in visuals) {
                switch (visual) {
                    case HtmlRenderEffectGroup effect: Visit(effect.Visuals, effect.Transform.Then(transform), word); break;
                    case HtmlRenderLogicalTextGroup logical: Visit(logical.Visuals, transform, logical.Text); break;
                    case HtmlRenderSemanticGroup semantic: Visit(semantic.Visuals, transform, word); break;
                    case HtmlRenderLayoutRegion region: Visit(region.Visuals, transform, word); break;
                    case HtmlRenderClipGroup clip: Visit(clip.Visuals, transform, word); break;
                    default:
                        OfficePoint[] corners = {
                            transform.TransformPoint(new OfficePoint(visual.X, visual.Y)),
                            transform.TransformPoint(new OfficePoint(visual.X + visual.Width, visual.Y)),
                            transform.TransformPoint(new OfficePoint(visual.X, visual.Y + visual.Height)),
                            transform.TransformPoint(new OfficePoint(visual.X + visual.Width, visual.Y + visual.Height))
                        };
                        result.Add(new Painted(visual, word.Length > 0 ? word : (visual as HtmlRenderText)?.Text ?? string.Empty,
                            new OfficeRectangle(corners.Min(point => point.X), corners.Min(point => point.Y),
                                corners.Max(point => point.X), corners.Max(point => point.Y))));
                        break;
                }
            }
        }
    }

    private sealed record Painted(HtmlRenderVisual Visual, string Word, OfficeRectangle Bounds);
    private readonly record struct OfficeRectangle(double Left, double Top, double Right, double Bottom) {
        internal double Width => Right - Left;
        internal double Height => Bottom - Top;
    }
}
