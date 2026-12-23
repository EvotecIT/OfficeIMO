using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingSvgNestingTests {
    [Theory]
    [InlineData("g")]
    [InlineData("svg")]
    public void ElementsNestedPastTheLimitAreNotDrawn(string element) {
        const int depth = 50_000;
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='20' height='20'>");
        for (int index = 0; index < depth; index++) svg.Append('<').Append(element).Append('>');
        for (int index = 0; index < depth; index++) svg.Append("</").Append(element).Append('>');
        svg.Append("</svg>");

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), null, out _, out _));
    }
}
