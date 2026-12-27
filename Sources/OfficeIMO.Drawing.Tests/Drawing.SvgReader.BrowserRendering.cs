using OfficeIMO.TestAssets;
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
    // Winding rules, em lengths and filter regions.
    [InlineData("<clipPath id='c' clipPathUnits='objectBoundingBox' clip-rule='evenodd'><path d='M0 0H1V1H0Z M.5 0H1V1H.5Z'/></clipPath><rect width='40' height='20' fill='red' clip-path='url(#c)'/>", Red, None)]
    [InlineData("<path d='M20 0V20' stroke='red' style='stroke-width:1em;font-size:32px'/>", Red, Red)]
    [InlineData("<filter id='f' filterUnits='userSpaceOnUse' x='0' y='0' width='20' height='20'><feOffset/></filter><rect width='40' height='20' fill='red' filter='url(#f)'/>", Red, None)]
    // The attribute takes plain numbers and the property needs units. A transform that breaks this is ignored.
    [InlineData("<rect width='10' height='20' fill='red' transform='translate(25px)'/>", Red, None)]
    [InlineData("<rect width='10' height='20' fill='red' style='transform:translate(25px)'/>", None, Red)]
    [InlineData("<rect width='10' height='20' fill='red' style='transform:translate(25)'/>", Red, None)]
    [InlineData("<rect width='10' height='20' fill='red' style='transform:rotate(1e307turn)'/>", Red, None)]
    // Conditions of a style sheet are tested against the picture.
    [InlineData("<style>rect{fill:red} @media (min-width:600px){rect{fill:blue}} @media screen and (max-width:100px){.a{fill:lime}} @supports (madeup:1){rect{fill:blue}}</style><rect width='10' height='20'/><rect class='a' x='20' width='20' height='20'/>", Red, Lime)]
    // Embedded pictures and labels stay in their boxes.
    [InlineData("<image width='10' height='20' preserveAspectRatio='xMinYMid slice' href=\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='40' height='20'%3E%3Crect width='40' height='20' fill='red'/%3E%3C/svg%3E\"/>", Red, None)]
    [InlineData("<foreignObject width='10' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='width:40px;height:20px;background:red'></div></foreignObject>", Red, None)]
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='display:flex'><div style='width:10px;height:20px;background:red;opacity:0'></div><div style='width:30px;height:20px;background:red'></div></div></foreignObject>", None, Red)]
    [InlineData("<pattern id='p' patternUnits='userSpaceOnUse' width='10' height='10' viewBox='0 0 100 100'><rect width='100%' height='100%' fill='red'/></pattern><rect width='40' height='20' fill='url(#p)'/>", Red, Red)]
    [InlineData("<pattern id='p' patternUnits='userSpaceOnUse' width='20' height='20'><rect x='25%' width='25%' height='100%' fill='red'/></pattern><rect width='40' height='20' fill='url(#p)'/>", None, Red)]
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='display:flex;visibility:hidden'><div style='width:20px;height:20px;background:red'></div><div style='width:20px;height:20px;background:red;visibility:visible'></div></div></foreignObject>", None, Red)]
    [InlineData("<mask id='m' maskContentUnits='objectBoundingBox'><rect width='1.25%' height='5%' fill='white'/></mask><rect width='40' height='20' fill='red' mask='url(#m)'/>", Red, None)]
    [InlineData("<path d='M0 10H1' stroke='red' pathLength='1e300' stroke-dasharray='1e-100 1e-100'/><rect width='40' height='20' fill='red'/>", Red, Red)]
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='width:20px;height:20px;background:red!important;background:blue'></div></foreignObject>", Red, None)]
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='font:4.5px/ 2 Arial'><span style='visibility:hidden'>A</span><div style='height:2px;background:red'></div></div></foreignObject>", Red, Red)]
    [InlineData("<rect width='10' height='20' fill='red' style='transform:translateX(12.5px) scaleX(2)'/>", None, Red)]
    [InlineData("<pattern id='b' patternUnits='userSpaceOnUse' width='20' height='20'><rect width='50%' height='100%' fill='red'/></pattern><pattern id='p' href='#b' viewBox='0 0 40 40'/><pattern id='q' href='#b' viewBox='0 0 20 20'/><rect width='20' height='20' fill='url(#p)'/><rect x='20' width='20' height='20' fill='url(#q)'/>", Red, None)]
    [InlineData("<g font-size='5'><foreignObject width='40' height='20' style='font-size:2em'><div xmlns='http://www.w3.org/1999/xhtml' style='width:2em;height:20px;background:red'></div></foreignObject></g>", Red, None)]
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='line-height:60px;font:6px Arial'><span style='visibility:hidden'>A</span><div style='height:12px;background:red'></div></div></foreignObject>", Red, Red)]
    [InlineData("<filter id='f' filterUnits='userSpaceOnUse' x='0' y='0' width='20' height='20'><feFlood flood-color='red' x='0' y='-40' width='20' height='80'/><feOffset/></filter><rect width='20' height='20' transform='rotate(90 10 10)' filter='url(#f)'/>", Red, None)]
    // Gradients and patterns of the element that shows the content cover all of it, in the coordinates of that element.
    [InlineData("<linearGradient id='g'><stop offset='.5' stop-color='red'/><stop offset='.5' stop-color='blue'/></linearGradient><defs><g id='t' fill='context-fill'><rect width='10' height='20'/><rect x='25' width='15' height='20'/></g></defs><use href='#t' fill='url(#g)'/>", Red, Blue)]
    [InlineData("<pattern id='p' patternUnits='userSpaceOnUse' width='40' height='20'><rect width='20' height='20' fill='red'/><rect x='20' width='20' height='20' fill='lime'/></pattern><defs><rect id='t' width='40' height='20' fill='context-fill' transform='translate(20)'/></defs><use href='#t' x='-20' width='9' fill='url(#p)'/>", Lime, Red)]
    [InlineData("<linearGradient id='g'><stop offset='.5' stop-color='red'/><stop offset='.5' stop-color='blue'/></linearGradient><symbol id='t' viewBox='0 0 4 2'><rect width='4' height='2' fill='context-stroke'/></symbol><use href='#t' width='40' height='20' stroke='url(#g)'/>", Red, Blue)]
    [InlineData("<linearGradient id='g'><stop offset='.5' stop-color='red'/><stop offset='.5' stop-color='blue'/></linearGradient><defs><rect id='a' x='20' width='20' height='20' fill='context-fill'/><g id='t'><rect width='20' height='20' fill='context-fill'/><use href='#a' fill='context-fill'/></g></defs><use href='#t' fill='url(#g)'/>", Red, Blue)]
    [InlineData("<linearGradient id='g'><stop offset='.5' stop-color='red'/><stop offset='.5' stop-color='blue'/></linearGradient><marker id='m' markerUnits='userSpaceOnUse' markerWidth='10' markerHeight='20' refX='5' refY='10'><rect width='10' height='20' fill='context-stroke'/></marker><path d='M5 9L30 11' stroke='url(#g)' marker-start='url(#m)' marker-end='url(#m)'/>", Red, Blue)]
    // The content of a marker ends at its box.
    [InlineData("<marker id='m' markerUnits='userSpaceOnUse' viewBox='0 0 10 20' markerWidth='10' markerHeight='20'><rect width='40' height='20' fill='red'/></marker><path d='M0 0H1' marker-start='url(#m)'/>", Red, None)]
    // A pattern covers a shape that starts outside the picture and is moved into it.
    [InlineData("<pattern id='p' patternUnits='userSpaceOnUse' width='40' height='20'><rect width='20' height='20' fill='red'/><rect x='20' width='20' height='20' fill='lime'/></pattern><rect x='-40' width='40' height='20' fill='url(#p)' transform='translate(40)'/>", Red, Lime)]
    // Sizes in labels keep to their valid limits.
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='width:100%;max-width:20px;height:20px;max-height:-1px;background:red'></div></foreignObject>", Red, None)]
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='height:1px;min-height:20px;background:red'></div></foreignObject>", Red, Red)]
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='font:6px/8px Arial'><span style='visibility:hidden'>A</span><br style='display:none'/><span style='visibility:hidden'>B</span><div style='height:8px;background:red'></div></div></foreignObject>", Red, Red)]
    [InlineData("<filter id='f' x='0' y='0' width='1' height='1' color-interpolation-filters='sRGB'><feColorMatrix values='0 0 0 0 1e10 0 0 0 0 0 0 0 0 0 0 0 0 0 1 0'/></filter><rect width='40' height='20' fill='blue' filter='url(#f)'/>", Red, Red)]
    // A box in a label cuts off its content, and a column stretches the items that have no width.
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='width:20px;height:20px;overflow:hidden'><div style='width:40px;height:20px;background:red'></div></div></foreignObject>", Red, None)]
    [InlineData("<foreignObject width='2' height='2' style='overflow:visible'><div xmlns='http://www.w3.org/1999/xhtml' style='width:20px;height:20px;overflow:hidden'><div style='width:40px;height:20px;background:red'></div></div></foreignObject>", Red, None)]
    [InlineData("<foreignObject width='2' height='2' transform='rotate(180 20 10)' style='overflow:visible'><div xmlns='http://www.w3.org/1999/xhtml' style='width:20px;height:20px;overflow:hidden'><div style='width:40px;height:20px;background:red'></div></div></foreignObject>", None, Red)]
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='display:flex;flex-direction:column'><div style='height:20px;background:red'></div></div></foreignObject>", Red, Red)]
    [InlineData("<foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='display:flex;flex-direction:column;align-items:flex-start'><div style='height:20px;background:red'></div></div></foreignObject>", None, None)]
    [InlineData("<marker id='m' opacity='0' markerUnits='userSpaceOnUse' markerWidth='40' markerHeight='20'><rect width='40' height='20' fill='red'/></marker><path d='M0 0H1' marker-start='url(#m)'/>", None, None)]
    [InlineData("<rect width='10' height='20' fill='red' style='transform:translate(20px 0px)'/>", Red, None)]
    [InlineData("<style>svg{font-size:32px}</style><rect width='1rem' height='20' fill='red'/>", Red, Red)]
    // Percentages inside a pattern do not stay with an element that is shown outside it too.
    [InlineData("<defs><pattern id='p' patternUnits='userSpaceOnUse' width='4' height='4' viewBox='0 0 4 4'><rect id='a' width='50%' height='100%' fill='red'/></pattern></defs><rect width='40' height='1' fill='url(#p)'/><use href='#a'/>", Red, None)]
    // Filter steps inherit their color space, and results beyond the range of numbers stay defined.
    [InlineData("<filter id='f' x='0' y='0' width='1' height='1' color-interpolation-filters='sRGB'><feFlood flood-color='#808080'/><feColorMatrix style='color-interpolation-filters:unset' values='.5 0 0 0 0 0 .5 0 0 0 0 0 .5 0 0 0 0 0 1 0'/></filter><rect width='40' height='20' filter='url(#f)'/>", "#404040", "#404040")]
    [InlineData("<filter id='f' x='0' y='0' width='1' height='1'><feConvolveMatrix order='2' kernelMatrix='1e308 1e308 1e308 1e308'/></filter><rect width='40' height='20' fill='red' filter='url(#f)'/>", None, None)]
    [InlineData("<filter id='f' x='0' y='0' width='1' height='1' color-interpolation-filters='sRGB'><feComponentTransfer><feFuncR type='gamma' amplitude='-1' exponent='-1'/></feComponentTransfer></filter><rect width='40' height='20' fill='blue' filter='url(#f)'/>", Blue, Blue)]
    // The font size of the outermost element counts once inside definitions, and their percentages follow its viewport.
    [InlineData("<style>svg{font-size:2rem}</style><pattern id='p' width='40' height='20' patternUnits='userSpaceOnUse'><rect width='.5em' height='20' fill='red'/></pattern><rect width='40' height='20' fill='url(#p)'/>", Red, None)]
    [InlineData("<pattern id='p' width='4' height='2' patternUnits='userSpaceOnUse'><rect width='10%' height='2' fill='red'/></pattern><symbol id='s' viewBox='0 0 4 2'><rect width='4' height='2' fill='url(#p)'/></symbol><use href='#s' width='40' height='20'/>", Red, Red)]
    // A filter that shows another element does not hide context paint after it.
    [InlineData("<filter id='f' x='0' y='0' width='1' height='1'><feImage href='#a'/></filter><defs><rect id='a' width='10' height='20' fill='lime'/><rect id='c' x='20' width='20' height='20' fill='context-fill'/></defs><rect width='10' height='20' filter='url(#f)'/><use href='#c' fill='red'/>", Lime, Red)]
    // The opacity around a marker's definition is not that of the marker, and a view box replaces the content units of a pattern.
    [InlineData("<g opacity='.5'><marker id='m' markerUnits='userSpaceOnUse' markerWidth='10' markerHeight='20' refX='5' refY='10'><rect width='10' height='20' fill='red'/></marker></g><path d='M5 10H30' marker-start='url(#m)' marker-end='url(#m)'/>", Red, Red)]
    [InlineData("<pattern id='p' width='10' height='20' patternUnits='userSpaceOnUse' viewBox='0 0 10 20' patternContentUnits='objectBoundingBox'><rect width='10' height='20' fill='red'/></pattern><marker id='m' markerUnits='userSpaceOnUse' markerWidth='10' markerHeight='20' refX='5' refY='10'><rect width='10' height='20' fill='context-stroke'/></marker><path d='M5 10H30' stroke='url(#p)' marker-start='url(#m)' marker-end='url(#m)'/>", Red, Red)]
    public void DrawsWhatABrowserShows(string content, string left, string right) {
        OfficeRasterImage image = Render(content);

        Assert.Equal((left, right), (Color(image, 5), Color(image, 30)));
    }

    [Fact]
    public void PercentagesKeepTheirSizeInAViewBoxBeyondTheLimits() {
        byte[] svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='40' height='20' viewBox='0 0 200000 100000'>" +
            "<rect width='100%' height='100%' fill='red'/><rect x='50%' width='50%' height='100000' fill='blue'/>" +
            "<path d='M0 90000H200000' stroke='lime' stroke-width='10%'/></svg>");

        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out int unsupported));

        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing!);
        Assert.Equal(0, unsupported);
        Assert.Equal(OfficeColor.Red, image.GetPixel(image.Width / 8, image.Height / 2));
        Assert.Equal(OfficeColor.Blue, image.GetPixel(image.Width * 3 / 4, image.Height / 2));
        Assert.Equal(OfficeColor.Lime, image.GetPixel(image.Width / 8, (int)(image.Height * 0.85D)));
    }

    [Fact]
    public void AuthoredTextLengthsMoveFittedTextAsAWhole() {
        OfficeDrawingText[] texts = Texts("<text y='15' font-size='4' textLength='40'><tspan textLength='20'>AB</tspan>CD</text>");
        // The first two letters keep their 20 units, and the space around the others is equal.
        Assert.Equal(new[] { "A", "B", "C", "D" }, texts.Select(text => text.Text));
        Assert.Equal(20D, Right(texts[1]), 3);
        Assert.Equal(40D, Right(texts[3]), 3);
        Assert.Equal(texts[2].X - Right(texts[1]), texts[3].X - Right(texts[2]), 3);

        // Fitted letters count towards the limit on runs, so the text after them stays whole.
        string letters = new string('A', 3000);
        Assert.True(Texts($"<text font-size='1' textLength='8000'><tspan textLength='4000'>{letters}</tspan>{letters}</text>").Length <= 4096);

        // One letter has no gap to spread, and a path ignores the other coordinate.
        Assert.Equal(Texts("<text y='15' font-size='4'>A</text>")[0].Width, Texts("<text y='15' font-size='4' textLength='30'>A</text>")[0].Width, 3);
        // The font joins these two letters into one shape, which leaves a gap only between two such words.
        const string joined = "\u0644\u0627";
        OfficeDrawingText natural = Assert.Single(Texts($"<text y='15' font-size='4' font-family='Arabic'>{joined}</text>"));
        OfficeDrawingText alone = Assert.Single(Texts($"<text y='15' font-size='4' font-family='Arabic' textLength='30'>{joined}</text>"));
        Assert.Equal((natural.X, natural.Width), (alone.X, alone.Width));
        OfficeDrawingText[] pair = Texts($"<text y='15' font-size='4' font-family='Arabic' textLength='30'><tspan>{joined}</tspan><tspan fill='red'>{joined}</tspan></text>");
        Assert.Equal(2, pair.Length);
        Assert.Equal(0D, pair.Min(text => text.X), 3);
        Assert.Equal(30D, pair.Max(Right), 3);
        const string path = "<path id='t' d='M0 15H40' fill='none'/>";
        Assert.Equal(Color(path, ""), Color(path, " y='90'"));

        static byte[] Color(string path, string position) =>
            Render(path + $"<text font-size='12'><textPath href='#t'><tspan{position}>MMM</tspan></textPath></text>").GetPixels();
    }

    [Fact]
    public void SpacingLiesBetweenLettersAndWordsAsTheyAreSeen() {
        const string words = "\u05D0\u05D1 \u05D2\u05D3", letters = "\u05D0\u05D1\u05D2", mixed = "\u05D01\u05D1";
        double plain = Texts($"<text font-family='Hebrew' x='5' y='15' font-size='4'>{words}</text>").Max(Right);

        // The space of the first word is on its left, so the text still ends at its last letter.
        OfficeDrawingText[] spaced = Texts($"<text font-family='Hebrew' x='5' y='15' font-size='4' word-spacing='5'>{words}</text>").OrderBy(text => text.X).ToArray();
        Assert.Equal(plain + 5D, spaced.Max(Right), 3);
        Assert.Equal(5D, spaced[1].X - Right(spaced[0]), 3);
        Assert.Equal(OfficeTextDirection.RightToLeft, spaced[1].TextDirection);
        Assert.Equal(40D, Texts($"<text font-family='Hebrew' x='40' y='15' font-size='4' direction='rtl' word-spacing='5'>{words}</text>").Max(Right), 3);

        // Letter spacing stays on the right of every letter, and the gaps of textLength leave none at either end.
        Assert.Equal(35D, Texts($"<text font-family='Hebrew' x='40' y='15' font-size='4' direction='rtl' letter-spacing='5'>{letters}</text>").Max(Right), 3);
        foreach (string text in new[] { letters, mixed }) {
            foreach (string place in new[] { " x='5'", " x='35' text-anchor='end'", " x='35' direction='rtl'" }) {
                OfficeDrawingText[] fitted = Texts($"<text font-family='Hebrew' y='15' font-size='4' textLength='30'{place}>{text}</text>").OrderBy(letter => letter.X).ToArray();
                Assert.Equal((5D, 35D), (Math.Round(fitted[0].X, 3), Math.Round(Right(fitted[2]), 3)));
                Assert.Equal(fitted[1].X - Right(fitted[0]), fitted[2].X - Right(fitted[1]), 3);
            }
        }

        // Text between the parts of a fitted child adds a gap, and one word keeps the space on its left as well.
        Assert.Equal(35D, Texts("<text font-family='Hebrew' x='5' y='15' font-size='4' textLength='30'><tspan textLength='15' letter-spacing='1' lengthAdjust='spacingAndGlyphs'>\u05D01</tspan>2C</text>").Max(Right), 3);
        Assert.Equal(35D, Texts("<text font-family='Hebrew' x='35' y='15' font-size='4' direction='rtl' word-spacing='5' xml:space='preserve'>\u05D0\u05D1 </text>").Max(Right), 3);
        // A dx before a scaled element moves it once, so it stays left of the letter after it.
        OfficeRasterImage scaled = Render("<text font-family='Hebrew' dx='10' y='15' font-size='12'>\u05D0<tspan fill='red' textLength='13' lengthAdjust='spacingAndGlyphs'>B</tspan><tspan fill='blue'>D</tspan></text>", TestFonts());
        Assert.True(Columns(scaled, pixel => pixel.R > 200 && pixel.B < 100).Max() < Columns(scaled, pixel => pixel.B > 200 && pixel.R < 100).Min());

        // The same holds for the text after a scaled element that has a dx inside.
        scaled = Render("<text font-family='Hebrew' x='1' dx='0 0 4 0' y='15' font-size='8'>\u05D0<tspan fill='red' textLength='24' lengthAdjust='spacingAndGlyphs'>BC</tspan><tspan fill='blue'>D</tspan></text>", TestFonts());
        Assert.True(Columns(scaled, pixel => pixel.R > 200 && pixel.B < 100).Max() < Columns(scaled, pixel => pixel.B > 200 && pixel.R < 100).Min());
        // Letters cut from shaped text are not kerned again, so the gaps between them are equal.
        OfficeDrawingText[] kerned = Texts("<text font-family='Kerned' x='1' y='15' font-size='4' textLength='30'>AATa\u0301</text>");
        for (int index = 2; index < kerned.Length; index++)
            Assert.Equal(kerned[1].X - Right(kerned[0]), kerned[index].X - Right(kerned[index - 1]), 3);

        // A letter inside a joined shape can have its own x, while dx leaves the shape whole.
        Assert.Equal(new[] { 5D, 30D }, Texts("<text x='5 30' y='15' font-size='4' font-family='Arabic'>\u0644\u0627</text>").Select(text => text.X));
        Assert.Single(Texts("<text x='5' dx='0 9' y='15' font-size='4' font-family='Arabic'>\u0644\u0627</text>"));
    }

    [Fact]
    public void ShapingNeverCostsTextOrCountsAsMissingContent() {
        // Every line is cut into an Arabic and a number piece, and the pieces do not use up the room for the lines after them.
        string lines = string.Concat(Enumerable.Repeat("<tspan x='5' y='15'>\u06281</tspan>", 3500));
        Assert.Equal(3500, string.Concat(Texts($"<text font-size='4' font-family='Arabic'>{lines}</text>").Select(text => text.Text)).Count(letter => letter == '1'));

        // Letters that are placed one by one share a limit in a document. Past it they keep their places, without joined forms.
        string placed = string.Concat(Enumerable.Repeat($"<text x='5' y='15' font-size='1' rotate='0' font-family='Arabic'>{new string('\u0628', 3000)}</text>", 22));
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(Document(placed).Replace("width='40'", "width='4000'")), TestFonts(), out OfficeDrawing? many, out _));
        OfficeDrawingText[] letters = Flatten(many!).ToArray();
        Assert.Equal(66000, letters.Length);
        Assert.NotNull(letters[0].PreparedShaping);
        Assert.Null(letters[65999].PreparedShaping);

        // This font has no anchors for the mark, so the mark is only placed approximately.
        var options = new OfficeSvgDrawingReaderOptions();
        options.Fonts.Add("Plain", ManagedTextShapingTestAssets.CreateFont(0x0627, 0xFE8D, 0x064E));
        byte[] svg = Encoding.UTF8.GetBytes(Document("<text x='5' y='15' font-size='4' font-family='Plain'>\u0627\u064E</text>"));
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, options, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        Assert.Equal("\u0627\u064E", Assert.Single(Assert.IsType<OfficeDrawingGroup>(Assert.Single(drawing!.Elements)).Drawing.Elements.OfType<OfficeDrawingText>()).Text);
    }

    private static IEnumerable<OfficeDrawingText> Flatten(OfficeDrawing drawing) =>
        drawing.Elements.SelectMany(element => element is OfficeDrawingGroup group ? Flatten(group.Drawing) : element is OfficeDrawingText text ? new[] { text } : Enumerable.Empty<OfficeDrawingText>());
    private static int[] Columns(OfficeRasterImage image, Func<OfficeColor, bool> matches) =>
        Enumerable.Range(0, image.Width).Where(x => Enumerable.Range(0, image.Height).Any(y => matches(image.GetPixel(x, y)))).ToArray();
    private static OfficeSvgDrawingReaderOptions TestFonts() {
        var options = new OfficeSvgDrawingReaderOptions();
        foreach ((string name, string file) in new[] { ("Arabic", "NotoSansArabic-Regular.ttf"), ("Hebrew", "OpenSans-Bold.ttf"), ("Kerned", "SourceSansPro-Regular.otf") })
            options.Fonts.Add(name, File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", file)));
        return options;
    }
    private static double Right(OfficeDrawingText text) => text.X + text.Width;
    private static OfficeDrawingText[] Texts(string content) {
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(Document(content)), TestFonts(), out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        return Assert.IsType<OfficeDrawingGroup>(Assert.Single(drawing!.Elements)).Drawing.Elements.OfType<OfficeDrawingText>().ToArray();
    }

    [Theory]
    [InlineData("<rect width='.0002' height='.0001' fill='url(#g)'/>", true)]
    [InlineData("<path d='M0 0H.0002V.0001H0Z' fill='url(#g)'/>", true)]
    [InlineData("<path d='M0 .00005H.0002' stroke='url(#g)' stroke-width='.0001'/>", false)]
    public void OnlyShapesWithoutAnExtentLoseTheirBoxGradient(string shape, bool painted) {
        byte[] svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='40' height='20' viewBox='0 0 .0002 .0001'>" +
            "<linearGradient id='g'><stop stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient>" + shape + "</svg>");

        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out _));

        Assert.Equal(painted, OfficeDrawingRasterRenderer.Render(drawing!).GetPixel(20, 10).A > 128);
    }

    [Theory]
    [InlineData("", 188)]
    [InlineData("color-interpolation-filters='sRGB'", 128)]
    public void TranslucentPaintMixesInTheColorSpaceOfItsFilter(string attributes, int expected) {
        OfficeRasterImage image = Render($"<filter id='f' x='0' y='0' width='1' height='1' {attributes}><feFlood flood-color='blue' result='b'/>" +
            "<feMerge><feMergeNode in='b'/><feMergeNode in='SourceGraphic'/></feMerge></filter><rect width='40' height='20' fill='red' fill-opacity='.5' filter='url(#f)'/>");

        Assert.InRange(image.GetPixel(20, 10).R, expected - 2, expected + 2);
    }

    /// <summary>The colors are those of a browser at the same points.</summary>
    [Theory]
    [InlineData("type='fractalNoise' baseFrequency='.02 .03' numOctaves='2' seed='7'", "422C42 4D326F 2E291D 3B404C")]
    [InlineData("baseFrequency='.05' numOctaves='3' seed='3'", "01060F 090908 28111F 182913")]
    public void NoiseIsTheSameAsInBrowsers(string attributes, string expected) {
        byte[] svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='60' height='60'><filter id='f' x='0' y='0' width='1' height='1' color-interpolation-filters='sRGB'>"
            + "<feTurbulence " + attributes + " result='n'/><feFlood flood-color='black'/><feMerge><feMergeNode/><feMergeNode in='n'/></feMerge></filter><rect width='60' height='60' filter='url(#f)'/></svg>");
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing!);
        string[] colors = expected.Split(' ');
        var points = new[] { (5, 5), (20, 10), (33, 47), (50, 30) };
        for (int index = 0; index < points.Length; index++) {
            OfficeColor color = image.GetPixel(points[index].Item1, points[index].Item2), wanted = OfficeColor.Parse("#" + colors[index]);
            Assert.InRange(Math.Max(Math.Abs(color.R - wanted.R), Math.Max(Math.Abs(color.G - wanted.G), Math.Abs(color.B - wanted.B))), 0, 3);
        }
    }

    [Fact]
    public void TheOpacityOfSvgPaintDoesNotReachLabels() {
        OfficeRasterImage image = Render("<foreignObject width='40' height='20' fill-opacity='0'><div xmlns='http://www.w3.org/1999/xhtml' style='font:bold 16px Arial;color:red'>MM</div></foreignObject>");

        Assert.Contains(Enumerable.Range(0, 800), index => image.GetPixel(index % 40, index / 40) is { R: > 200, G: < 60, A: > 128 });
    }

    [Fact]
    public void SpacingAfterTheLastWordMovesAnchoredText() {
        double Left(string attributes) {
            byte[] svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='100' height='40'><text x='90' y='30' text-anchor='end' word-spacing='20' xml:space='preserve'" + attributes + ">A </text></svg>");
            Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out _));
            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing!);
            return Enumerable.Range(0, 100).First(x => Enumerable.Range(0, 40).Any(y => image.GetPixel(x, y).A > 40));
        }

        Assert.InRange(Left(""), 50D, 60D);
        Assert.Equal(Left(" rotate='0'"), Left(""), 1D);
    }

    [Fact]
    public void TheRootBackgroundCanUseTheTextColor() {
        byte[] svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='40' height='20' style='color:red;background:currentcolor'/>");

        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out _));

        Assert.Equal(OfficeColor.Red, OfficeDrawingRasterRenderer.Render(drawing!).GetPixel(20, 10));
    }

    [Fact]
    public void AnApostropheInAFontNameKeepsTheFallbacks() {
        byte[] svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='40' height='20'><text x='5' y='15' font-size='8' font-family='\"Bob&apos;s-Regular\", Arial'>A</text></svg>");

        string? used = null;
        var options = new OfficeSvgDrawingReaderOptions { FontTextUsageObserver = (_, family, _) => used = family };

        Assert.True(OfficeSvgDrawingReader.TryRead(svg, options, out _, out _));

        Assert.Contains("Arial", OfficeFontFamilyParser.Parse(used));
    }

    [Theory]
    [InlineData("style='transform:rotate(180deg)'")]
    [InlineData("style='transform:rotate(180deg);transform-origin:50% 50%'")]
    [InlineData("transform='rotate(180)' transform-origin='20 10'")]
    public void TheRootTurnsAroundTheMiddleOfItsViewport(string attributes) {
        byte[] svg = Encoding.UTF8.GetBytes($"<svg xmlns='http://www.w3.org/2000/svg' width='40' height='20' viewBox='100 0 80 40' {attributes}><rect x='100' width='20' height='40' fill='red'/></svg>");

        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out int unsupported));

        Assert.Equal(0, unsupported);
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing!);
        Assert.Equal(0, image.GetPixel(5, 10).A);
        Assert.Equal(OfficeColor.Red, image.GetPixel(35, 10));
    }

    [Fact]
    public void StyleSheetWorkStaysLinearAndEndsWithAReport() {
        string statements = string.Concat(Enumerable.Repeat("@a;", 400_000));
        Assert.Equal(Red, Color(Render("<style>" + statements + "rect{fill:red}</style><rect width='10' height='20'/>"), 5));

        string rules = string.Concat(Enumerable.Range(0, 2_000).Select(index => $".c{index}{{color:red}}"));
        string labels = string.Concat(Enumerable.Repeat("<span>a</span>", 2_000));
        byte[] svg = Encoding.UTF8.GetBytes(Document("<style>" + rules + "</style><foreignObject width='40' height='20'><div xmlns='http://www.w3.org/1999/xhtml'>" + labels + "</div></foreignObject>"));
        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out _, out int unsupported));
        Assert.Equal(1, unsupported);
    }

    [Fact]
    public void PatternsThatNeedThemselvesAndDeepNestingEndWithoutUsingUpTheStack() {
        string self = "<pattern id='p' width='1' height='1'><rect width='40' height='20' fill='red'/><rect width='40' height='20' fill='url(#p)'/></pattern><rect width='10' height='20' fill='url(#p)'/>";
        string deep = "<pattern id='p0' width='1' height='1'><rect width='40' height='20' fill='red'/></pattern>" +
            string.Concat(Enumerable.Range(1, 200).Select(index => $"<pattern id='p{index}' width='1' height='1'><rect width='40' height='20' fill='url(#p{index - 1})'/></pattern>")) +
            "<rect width='10' height='20' fill='url(#p200)'/>";
        string? color = null;
        Exception? failure = null;
        var thread = new Thread(() => {
            try {
                Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(Document(deep)), null, out _, out _));
                color = Color(Render(self), 5);
            } catch (Exception exception) {
                failure = exception;
            }
        }, 256 * 1024);
        thread.Start();
        thread.Join();

        Assert.Null(failure);
        Assert.Equal(Red, color);
    }

    private static string Color(OfficeRasterImage image, int x) {
        OfficeColor color = image.GetPixel(x, 10);
        return color.A < 128 ? None : $"#{color.R:X2}{color.G:X2}{color.B:X2}";
    }

    private static string Document(string content) =>
        "<svg xmlns='http://www.w3.org/2000/svg' xmlns:xlink='http://www.w3.org/1999/xlink' width='40' height='20'>" + content + "</svg>";

    private static OfficeRasterImage Render(string content, OfficeSvgDrawingReaderOptions? options = null) {
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(Document(content)), options, out OfficeDrawing? drawing, out _));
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
    [InlineData("<foreignObject width='20' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='background:linear-gradient(red,blue)'>A</div></foreignObject>", false)]
    [InlineData("<foreignObject width='20' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='opacity:.5'>A</div></foreignObject>", false)]
    [InlineData("<foreignObject width='20' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='letter-spacing:4px'>A</div></foreignObject>", false)]
    [InlineData("<rect width='20' height='20' style='transform:translateZ(5px)'/>", false)]
    [InlineData("<foreignObject width='20' height='20'><div xmlns='http://www.w3.org/1999/xhtml'><span style='border:1px solid red'>A</span></div></foreignObject>", false)]
    [InlineData("<image width='5' height='5' href='https://example.com/a.png'/>", false)]
    [InlineData("<style>rect:nth-child(2n){fill:red}</style><rect width='5' height='5'/>", false)]
    [InlineData("<style>rect[data-label=':hover']:last-child{fill:red}</style><rect width='5' height='5' data-label=':hover'/>", false)]
    [InlineData("<style>rect:not(.a):hover{fill:red}</style><rect width='5' height='5'/>", true)]
    [InlineData("<filter id='f'><feMadeUp/></filter><rect width='5' height='5' filter='url(#f)'/>", true)]
    // Nothing of a hidden label is missing, unless a part of it is visible again.
    [InlineData("<foreignObject width='20' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='visibility:hidden;filter:blur(1px)'>A</div></foreignObject>", true)]
    [InlineData("<foreignObject width='20' height='20'><div xmlns='http://www.w3.org/1999/xhtml' style='visibility:hidden;filter:blur(1px)'><b style='visibility:visible'>A</b></div></foreignObject>", false)]
    public void ReaderReportsOnlyWhatBrowsersWouldShow(string content, bool complete) {
        byte[] svg = System.Text.Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='20' height='20'>" + content + "</svg>");

        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out int unsupported));

        Assert.NotNull(drawing);
        Assert.Equal(complete, unsupported == 0);
    }
}
