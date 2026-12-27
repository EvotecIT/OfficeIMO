using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingSvgBrowserRenderingTests {
    private const string Red = "#FF0000", Lime = "#00FF00", Blue = "#0000FF", None = "";

    // Each picture is 40 by 20 and has one color at (5, 10) and one at (30, 10), as browsers show it.
    [Theory]
    // A symbol without a viewBox keeps the size of its content.
    [InlineData("<symbol id='s'><rect width='10' height='20' fill='red'/></symbol><use href='#s'/>", Red, None)]
    // The first element with an id is the one that is used, and a plain reference wins over the older attribute.
    [InlineData("<defs><rect id='a' width='10' height='20' fill='red'/><rect id='a' width='40' height='20' fill='blue'/></defs><use href='#a' xlink:href='#b'/>", Red, None)]
    // Paint that is missing falls back to the color after it.
    [InlineData("<rect width='40' height='20' fill='url(#missing) lime'/>", Lime, Lime)]
    // A gradient without a direction is its last color, and a box gradient on a flat line is no paint at all.
    [InlineData("<linearGradient id='g' x2='0'><stop stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient><linearGradient id='h' href='#g' x2='1'/><rect width='10' height='20' fill='url(#g)'/><path d='M20 10H40' stroke='url(#h)' stroke-width='8'/>", Blue, None)]
    [InlineData("<rect width='40' height='20' fill='red' style='filter:hue-rotate(0deg) invert(1)'/>", "#00FFFF", "#00FFFF")]
    [InlineData("<filter id='f' x='0' y='0' width='1' height='1'><feFlood flood-color='lime'/><feComposite in2='SourceGraphic' operator='in'/></filter><rect width='10' height='20' filter='url(#f)'/>", Lime, None)]
    // A filter that refers to nothing is ignored.
    [InlineData("<rect width='40' height='20' fill='red' filter='url(#missing)'/>", Red, Red)]
    [InlineData("<clipPath id='c' clipPathUnits='objectBoundingBox'><circle cx='.125' cy='.5' r='.2'/><rect x='.9' width='.1' height='1'/></clipPath><rect width='40' height='20' fill='red' clip-path='url(#c)'/>", Red, None)]
    [InlineData("<path d='M0 10H40' stroke='red' stroke-width='10' pathLength='4' stroke-dasharray='1 3'/>", Red, None)]
    [InlineData("<style>rect{fill:blue} g > rect.first{fill:red}</style><g><rect class='first' width='10' height='20'/><rect x='20' width='20' height='20'/></g>", Red, Blue)]
    // A path is drawn up to the first mistake in it.
    [InlineData("<path fill='red' d='M0 0H10V20H0Z M20 0H40V20H20 oops'/>", Red, Red)]
    // Pictures inside the picture and labels in HTML, which diagram programs write.
    [InlineData("<image width='10' height='20' preserveAspectRatio='none' href=\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='4' height='4'%3E%3Crect width='4' height='4' fill='red'/%3E%3C/svg%3E\"/>", Red, None)]
    [InlineData("<foreignObject width='10' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='width:10px;height:20px;background:red'></div></foreignObject>", Red, None)]
    public void DrawsWhatABrowserShows(string content, string left, string right) {
        OfficeRasterImage image = Render(content);

        Assert.Equal((left, right), (Color(image, 5), Color(image, 30)));
    }

    [Fact]
    public void PatternsThatNeedThemselvesAndDeepNestingEndWithoutUsingUpTheStack() {
        string self = "<pattern id='p' width='1' height='1'><rect width='40' height='20' fill='red'/><rect width='40' height='20' fill='url(#p)'/></pattern><rect width='10' height='20' fill='url(#p)'/>";
        string deep = "<pattern id='p0' width='1' height='1'><rect width='40' height='20' fill='red'/></pattern>" +
            string.Concat(Enumerable.Range(1, 200).Select(index => $"<pattern id='p{index}' width='1' height='1'><rect width='40' height='20' fill='url(#p{index - 1})'/></pattern>")) +
            "<rect width='10' height='20' fill='url(#p200)'/>";
        string? color = null;
        var thread = new Thread(() => {
            Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(Document(deep)), null, out _, out _));
            color = Color(Render(self), 5);
        }, 256 * 1024);
        thread.Start();
        thread.Join();

        Assert.Equal(Red, color);
    }

    private static string Color(OfficeRasterImage image, int x) {
        OfficeColor color = image.GetPixel(x, 10);
        return color.A < 128 ? None : $"#{color.R:X2}{color.G:X2}{color.B:X2}";
    }

    private static string Document(string content) =>
        "<svg xmlns='http://www.w3.org/2000/svg' xmlns:xlink='http://www.w3.org/1999/xlink' width='40' height='20'>" + content + "</svg>";

    private static OfficeRasterImage Render(string content) {
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(Document(content)), null, out OfficeDrawing? drawing, out _));
        return OfficeDrawingRasterRenderer.Render(drawing!);
    }

    [Theory]
    // Browsers draw the same picture without these, so documents that need a complete picture keep it.
    [InlineData("<metadata/><e:view xmlns:e='urn:editor'/><clipPath id='c'/><filter id='f'/><marker id='m'/><unknown/>", true)]
    [InlineData("<style>@import url('https://example.com/a.css'); @keyframes k{to{opacity:0}} rect:hover{fill:red} :root{fill:blue}</style>", true)]
    [InlineData("<rect width='0' height='5'/><path d='M1 1'/><line x1='0' y1='0' x2='9' y2='0' stroke='red' stroke-dasharray='0' stroke-linecap='null'/>", true)]
    [InlineData("<g clip-path='url(#none)' mask='url(#none)' filter='url(#none)'><rect width='5' height='5' fill='url(#none)'/></g>", true)]
    [InlineData("<foreignObject width='20' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='display:flex'>A</div></foreignObject>", true)]
    // These would be missing or different.
    [InlineData("<foreignObject width='20' height='20'><table xmlns='http://www.w3.org/1999/xhtml'><tr><td>A</td></tr></table></foreignObject>", false)]
    [InlineData("<image width='5' height='5' href='https://example.com/a.png'/>", false)]
    [InlineData("<style>rect:nth-child(2n){fill:red}</style><rect width='5' height='5'/>", false)]
    [InlineData("<filter id='f'><feTurbulence/></filter><rect width='5' height='5' filter='url(#f)'/>", false)]
    public void ReaderReportsOnlyWhatBrowsersWouldShow(string content, bool complete) {
        byte[] svg = System.Text.Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='20' height='20'>" + content + "</svg>");

        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out int unsupported));

        Assert.NotNull(drawing);
        Assert.Equal(complete, unsupported == 0);
    }
}
