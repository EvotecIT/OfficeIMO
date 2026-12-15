using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingSvgLogicalAlignmentTests {
    [Theory]
    [InlineData(OfficeAlignment.Start, 200D)]
    [InlineData(OfficeAlignment.End, 0D)]
    public void RightToLeftTextAnchorsLogicalAlignmentInsideItsBox(OfficeAlignment alignment, double expectedX) {
        OfficeDrawing drawing = new OfficeDrawing(200D, 40D)
            .AddText("שלום", 0D, 0D, 200D, 40D, alignment: alignment);

        string svg = Encoding.UTF8.GetString(drawing.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Match text = Regex.Match(svg, "<text[^>]*\\sx=\"(?<x>[-0-9.]+)\"[^>]*direction=\"rtl\"|<text[^>]*direction=\"rtl\"[^>]*\\sx=\"(?<x>[-0-9.]+)\"");

        Assert.True(text.Success, svg);
        Assert.Equal(expectedX, double.Parse(text.Groups["x"].Value, CultureInfo.InvariantCulture), 3);
    }
}
