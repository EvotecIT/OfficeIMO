using OfficeIMO.Drawing;
using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfTextCaseTests {
    [Fact]
    public void TransformTextCasePreservesRunFormatting() {
        RtfDocument document = RtfDocument.Create();
        RtfRun run = document.AddParagraph().AddText("Styled");
        run.Bold = true;
        run.Italic = true;
        run.UnderlineStyle = OfficeTextDecorationStyle.WavyDouble;
        run.DoubleStrikethrough = true;
        run.VerticalPosition = RtfVerticalPosition.Superscript;
        run.TransformTextCase(OfficeTextCase.ToggleCase);

        RtfRun actual = document.Paragraphs.Single().Runs.Single();
        Assert.Equal("sTYLED", actual.Text);
        Assert.True(actual.Bold);
        Assert.True(actual.Italic);
        Assert.Equal(OfficeTextDecorationStyle.WavyDouble, actual.UnderlineStyle);
        Assert.True(actual.DoubleStrikethrough);
        Assert.Equal(RtfVerticalPosition.Superscript, actual.VerticalPosition);
    }
}
