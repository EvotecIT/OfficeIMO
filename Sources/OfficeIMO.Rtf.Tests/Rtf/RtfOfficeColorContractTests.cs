using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfOfficeColorContractTests {
    [Fact]
    public void ColorsSetOnTheModelAreWrittenAndReadBackAsOfficeColors() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.BackgroundColor = OfficeColor.FromRgb(0xEE, 0xEE, 0xEE);
        paragraph.TopBorder.Style = RtfParagraphBorderStyle.Single;
        paragraph.TopBorder.Color = OfficeColor.FromRgb(0x44, 0x72, 0xC4);
        RtfRun run = paragraph.AddText("Coloured");
        run.ForegroundColor = OfficeColor.FromRgb(0xC0, 0x00, 0x00);
        run.HighlightColor = OfficeColor.FromRgb(0xFF, 0xFF, 0x00);
        paragraph.AddText(" same red").ForegroundColor = OfficeColor.FromRgb(0xC0, 0x00, 0x00);

        RtfDocument reloaded = RtfDocument.Parse(document.ToRtf());

        RtfParagraph readParagraph = Assert.Single(reloaded.Paragraphs);
        Assert.Equal(OfficeColor.FromRgb(0xEE, 0xEE, 0xEE), readParagraph.BackgroundColor);
        Assert.Equal(OfficeColor.FromRgb(0x44, 0x72, 0xC4), readParagraph.TopBorder.Color);
        Assert.Equal(OfficeColor.FromRgb(0xC0, 0x00, 0x00), readParagraph.Runs[0].ForegroundColor);
        Assert.Equal(OfficeColor.FromRgb(0xFF, 0xFF, 0x00), readParagraph.Runs[0].HighlightColor);
        Assert.Equal(OfficeColor.FromRgb(0xC0, 0x00, 0x00), readParagraph.Runs[1].ForegroundColor);
        Assert.Equal(4, reloaded.Colors.Count);
    }

    [Fact]
    public void ClearingAParsedColorRemovesItFromTheOutput() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red255\green0\blue0;}\pard\cf1 Red\par}");
        RtfRun run = Assert.Single(document.Paragraphs).Runs[0];
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), run.ForegroundColor);

        run.ForegroundColor = null;

        Assert.Null(Assert.Single(RtfDocument.Parse(document.ToRtf()).Paragraphs).Runs[0].ForegroundColor);
    }
}
