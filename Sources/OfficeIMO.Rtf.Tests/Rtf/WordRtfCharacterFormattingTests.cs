using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class WordRtfCharacterFormattingTests {
    [Fact]
    public void Word_Rtf_Bridge_RoundTrips_ScriptPositions_And_HalfPoint_FontSize() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.AddText("2").FontSize = OfficeIMO.OfficeLength.Points(17.5);
        paragraph.AddText("nd").Superscript();
        paragraph.AddText(" H");
        paragraph.AddText("2").Subscript();
        paragraph.AddText("O");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Equal("2nd H2O", rtfParagraph.ToPlainText());
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "2" && run.FontSize == OfficeLength.Points(17.5));
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "nd" && run.VerticalPosition == RtfVerticalPosition.Superscript);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "2" && run.VerticalPosition == RtfVerticalPosition.Subscript);

        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "nd" && run.Baseline == OfficeTextBaseline.Superscript);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "2" && run.FontSize?.ToPoints() == 17.5);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "2" && run.Baseline == OfficeTextBaseline.Subscript);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == " H" && run.VerticalTextAlignment == null);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "O" && run.VerticalTextAlignment == null);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Hidden_Text() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.AddText("Visible ");
        WordParagraph hidden = paragraph.AddText("Hidden");
        hidden.EditRun(xml => xml.RunProperties ??= new RunProperties());
        hidden.EditRun(xml => xml.RunProperties.Vanish = new Vanish());
        paragraph.AddText(" shown");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Hidden" && run.Hidden);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Hidden" && run.Hidden == true);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == " shown" && run.Hidden != true);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Double_Strike_And_Caps_Effects() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.AddText("Double").StrikethroughStyle(OfficeTextDecorationStyle.Double);
        paragraph.AddText("Caps").Capitalization(OfficeCapitalization.AllCaps);
        paragraph.AddText("Small").SmallCaps();
        paragraph.AddText("Plain");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Double" && run.DoubleStrikethrough);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Caps" && run.CapsStyle == RtfCapsStyle.Caps);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Small" && run.CapsStyle == RtfCapsStyle.SmallCaps);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Plain" && !run.DoubleStrikethrough && run.CapsStyle == RtfCapsStyle.None);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Double" && run.DoubleStrikethrough);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Caps" && run.Capitalization == OfficeCapitalization.AllCaps);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Small" && run.Capitalization == OfficeCapitalization.SmallCaps);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Plain" && !run.DoubleStrikethrough && run.Capitalization == OfficeCapitalization.None);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Double_Strike_And_Caps_Effects() {
        RtfDocument rtfDocument = RtfDocument.Create();
        RtfParagraph paragraph = rtfDocument.AddParagraph();
        paragraph.AddText("Double").StrikethroughStyle(OfficeTextDecorationStyle.Double);
        paragraph.AddText("Caps").CapsStyle(RtfCapsStyle.Caps);
        paragraph.AddText("Small").CapsStyle(RtfCapsStyle.SmallCaps);
        paragraph.AddText("Plain");

        using WordDocument word = rtfDocument.ToWord();

        Assert.Contains(word.Paragraphs, run => run.Text == "Double" && run.DoubleStrikethrough);
        Assert.Contains(word.Paragraphs, run => run.Text == "Caps" && run.Capitalization == OfficeCapitalization.AllCaps);
        Assert.Contains(word.Paragraphs, run => run.Text == "Small" && run.Capitalization == OfficeCapitalization.SmallCaps);
        Assert.Contains(word.Paragraphs, run => run.Text == "Plain" && !run.DoubleStrikethrough && run.Capitalization == OfficeCapitalization.None);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Outline_Shadow_Emboss_And_Imprint_Effects() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.AddText("Outline").Outline();
        paragraph.AddText("Shadow").Shadow();
        paragraph.AddText("Emboss").Emboss();
        WordParagraph imprint = paragraph.AddText("Imprint");
        imprint.EditRun(xml => xml.RunProperties ??= new RunProperties());
        imprint.EditRun(xml => xml.RunProperties.Imprint = new Imprint());
        paragraph.AddText("Plain");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Outline" && run.Outline);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Shadow" && run.Shadow);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Emboss" && run.Emboss);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Imprint" && run.Imprint);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Plain" && !run.Outline && !run.Shadow && !run.Emboss && !run.Imprint);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Outline" && run.Outline);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Shadow" && run.Shadow);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Emboss" && run.Emboss);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Imprint" && run.RunXml().RunProperties?.Imprint != null);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Plain" && !run.Outline && !run.Shadow && !run.Emboss && run.RunXml().RunProperties?.Imprint == null);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Outline_Shadow_Emboss_And_Imprint_Effects() {
        RtfDocument rtfDocument = RtfDocument.Create();
        RtfParagraph paragraph = rtfDocument.AddParagraph();
        paragraph.AddText("Outline").Outline();
        paragraph.AddText("Shadow").Shadow();
        paragraph.AddText("Emboss").Emboss();
        paragraph.AddText("Imprint").Imprint();
        paragraph.AddText("Plain");

        using WordDocument word = rtfDocument.ToWord();

        Assert.Contains(word.Paragraphs, run => run.Text == "Outline" && run.Outline);
        Assert.Contains(word.Paragraphs, run => run.Text == "Shadow" && run.Shadow);
        Assert.Contains(word.Paragraphs, run => run.Text == "Emboss" && run.Emboss);
        Assert.Contains(word.Paragraphs, run => run.Text == "Imprint" && run.RunXml().RunProperties?.Imprint != null);
        Assert.Contains(word.Paragraphs, run => run.Text == "Plain" && !run.Outline && !run.Shadow && !run.Emboss && run.RunXml().RunProperties?.Imprint == null);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Run_Highlight() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.AddText("Normal ");
        paragraph.AddText("Marked").Highlight(WordHighlightColor.Yellow);
        paragraph.AddText(" done");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        RtfRun marked = Assert.Single(rtfParagraph.Runs, run => run.Text == "Marked");
        Assert.Equal("#FFFF00", rtfDocument.GetColor(marked.HighlightColorIndex!.Value)!.ToString());
        Assert.Contains($@"\highlight{marked.HighlightColorIndex} Marked", rtf, StringComparison.Ordinal);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Marked" && run.Highlight == WordHighlightColor.Yellow);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Run_Highlight() {
        RtfDocument rtfDocument = RtfDocument.Create();
        int yellow = rtfDocument.AddColor(255, 255, 0);
        RtfParagraph paragraph = rtfDocument.AddParagraph("Normal ");
        paragraph.AddText("Marked").HighlightColor(yellow);
        paragraph.AddText(" done");

        using WordDocument word = rtfDocument.ToWord();

        Assert.Contains(word.Paragraphs, run => run.Text == "Marked" && run.Highlight == WordHighlightColor.Yellow);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Run_Font_And_Color() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.AddText("Normal ");
        paragraph.AddText("Styled").FontFamily("Consolas").Color(OfficeColor.Parse("4472C4"));
        paragraph.AddText(" done");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfFont consolasFont = Assert.Single(rtfDocument.Fonts, font => font.Name == "Consolas");
        Assert.Contains(rtfDocument.Colors, color => color.Red == 0x44 && color.Green == 0x72 && color.Blue == 0xC4);
        RtfRun styledRun = Assert.Single(Assert.Single(rtfDocument.Paragraphs).Runs, run => run.Text == "Styled");
        Assert.Equal(consolasFont.Id, styledRun.FontId);
        Assert.Equal("#4472C4", rtfDocument.GetColor(styledRun.ForegroundColorIndex!.Value)!.ToString());
        Assert.Contains(@"{\fonttbl", rtf, StringComparison.Ordinal);
        Assert.Contains($@"{{\f{consolasFont.Id} Consolas;}}", rtf, StringComparison.Ordinal);
        Assert.Contains($@"\f{consolasFont.Id} \cf{styledRun.ForegroundColorIndex} Styled", rtf, StringComparison.Ordinal);
        Assert.Contains(roundTrip.Paragraphs, run => run.Text == "Styled" && run.FontFamily == "Consolas" && run.Color == OfficeColor.Parse("4472C4"));
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Run_Font_And_Color() {
        RtfDocument rtfDocument = RtfDocument.Create();
        int fontId = rtfDocument.AddFont("Consolas");
        int colorId = rtfDocument.AddColor(0x44, 0x72, 0xC4);
        RtfParagraph paragraph = rtfDocument.AddParagraph("Normal ");
        RtfRun styled = paragraph.AddText("Styled");
        styled.FontId = fontId;
        styled.ForegroundColorIndex = colorId;
        paragraph.AddText(" done");

        using WordDocument word = rtfDocument.ToWord();

        Assert.Contains(word.Paragraphs, run => run.Text == "Styled" && run.FontFamily == "Consolas" && run.Color == OfficeColor.Parse("4472C4"));
    }
}
