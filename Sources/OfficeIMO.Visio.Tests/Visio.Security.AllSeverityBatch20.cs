using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class VisioAllSeverityBatch20SecurityTests {
    [Fact]
    public void ResizeToTextWithoutMaximumWidthPreservesAuthoredSpaces() {
        var compact = new VisioShape("compact", OfficeLength.Inches(2D), OfficeLength.Inches(2D), OfficeLength.Inches(0.2D), OfficeLength.Inches(0.2D), "A B");
        var spaced = new VisioShape("spaced", OfficeLength.Inches(2D), OfficeLength.Inches(2D), OfficeLength.Inches(0.2D), OfficeLength.Inches(0.2D), "A   B");
        var font = new OfficeFontInfo("Aptos", 12D);

        compact.ResizeToText(font, horizontalPadding: OfficeLength.Inches(0D), verticalPadding: OfficeLength.Inches(0D), minimumWidth: OfficeLength.Inches(0D), minimumHeight: OfficeLength.Inches(0D));
        spaced.ResizeToText(font, horizontalPadding: OfficeLength.Inches(0D), verticalPadding: OfficeLength.Inches(0D), minimumWidth: OfficeLength.Inches(0D), minimumHeight: OfficeLength.Inches(0D));

        Assert.True(spaced.Width.ToInches() > compact.Width.ToInches());
    }
}
