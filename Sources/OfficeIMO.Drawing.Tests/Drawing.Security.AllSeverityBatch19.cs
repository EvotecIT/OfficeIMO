using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void PositionedTextUsesTheFrameWidthWhenAdvanceIsOmitted() {
        var drawing = new OfficeDrawing(100D, 40D);
        drawing.AddPositionedText("text", 0D, 0D, 80D, 20D, null, null, OfficeAlignment.Left, null);
        var text = Assert.IsType<OfficeDrawingText>(Assert.Single(drawing.Elements));
        Assert.Equal(80D, text.TextAdvanceWidth);
    }

    [Fact]
    public void AddPositionedTextRetainsNamedAdvanceSourceContract() {
        OfficeDrawing drawing = new OfficeDrawing(100D, 40D)
            .AddPositionedText(
                "positioned",
                0D,
                0D,
                80D,
                20D,
                textAdvanceWidth: 60D);

        Assert.Equal(
            60D,
            Assert.IsType<OfficeDrawingText>(Assert.Single(drawing.Elements)).TextAdvanceWidth);
    }
}
