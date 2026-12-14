using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfParagraphFormattingTests {
    [Fact]
    public void Read_Binds_Paragraph_Shading_And_Borders_Without_Leaking() {
        const string rtf = @"{\rtf1\ansi{\colortbl;\red230\green242\blue255;\red68\green114\blue196;\red0\green170\blue85;}\pard\cbpat1\brdrt\brdrs\brdrw12\brdrcf2\brdrl\brdrdb\brdrw8\brdrcf3 Boxed\par\pard Plain\par}";

        RtfReadResult result = RtfDocument.Parse(rtf);

        Assert.Equal(rtf, result.ToRtfLossless());
        Assert.Equal(2, result.Document.Paragraphs.Count);
        RtfParagraph boxed = result.Document.Paragraphs[0];
        Assert.Equal("Boxed", boxed.ToPlainText());
        Assert.Equal(1, boxed.BackgroundColorIndex);
        Assert.Equal(RtfParagraphBorderStyle.Single, boxed.TopBorder.Style);
        Assert.Equal(OfficeLength.Points(0.6), boxed.TopBorder.Width);
        Assert.Equal(2, boxed.TopBorder.ColorIndex);
        Assert.Equal(RtfParagraphBorderStyle.Double, boxed.LeftBorder.Style);
        Assert.Equal(OfficeLength.Points(0.4), boxed.LeftBorder.Width);
        Assert.Equal(3, boxed.LeftBorder.ColorIndex);

        RtfParagraph plain = result.Document.Paragraphs[1];
        Assert.Equal("Plain", plain.ToPlainText());
        Assert.Null(plain.BackgroundColorIndex);
        Assert.False(plain.TopBorder.HasAnyValue);
        Assert.False(plain.LeftBorder.HasAnyValue);
    }

    [Fact]
    public void Write_And_Read_Paragraph_Shading_And_Borders_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        int fill = document.AddColor(0xE6, 0xF2, 0xFF);
        int topColor = document.AddColor(0x44, 0x72, 0xC4);
        int leftColor = document.AddColor(0x00, 0xAA, 0x55);
        RtfParagraph boxed = document.AddParagraph("Boxed");
        boxed.BackgroundColor(fill)
            .Border(RtfParagraphBorderSide.Top, RtfParagraphBorderStyle.Single, width: OfficeLength.Points(0.6), colorIndex: topColor)
            .Border(RtfParagraphBorderSide.Left, RtfParagraphBorderStyle.Double, width: OfficeLength.Points(0.4), colorIndex: leftColor)
            .Border(RtfParagraphBorderSide.Bottom, RtfParagraphBorderStyle.Dotted)
            .Border(RtfParagraphBorderSide.Right, RtfParagraphBorderStyle.Dashed);
        document.AddParagraph("Plain");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        RtfReadResult read = RtfDocument.Parse(rtf);

        Assert.Contains(@"\cbpat1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\brdrt\brdrs\brdrw12\brdrcf2", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\brdrl\brdrdb\brdrw8\brdrcf3", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\brdrb\brdrdot", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\brdrr\brdrdash", rtf, StringComparison.Ordinal);

        RtfParagraph readBoxed = read.Document.Paragraphs[0];
        Assert.Equal(fill, readBoxed.BackgroundColorIndex);
        Assert.Equal(RtfParagraphBorderStyle.Single, readBoxed.TopBorder.Style);
        Assert.Equal(OfficeLength.Points(0.6), readBoxed.TopBorder.Width);
        Assert.Equal(topColor, readBoxed.TopBorder.ColorIndex);
        Assert.Equal(RtfParagraphBorderStyle.Double, readBoxed.LeftBorder.Style);
        Assert.Equal(OfficeLength.Points(0.4), readBoxed.LeftBorder.Width);
        Assert.Equal(leftColor, readBoxed.LeftBorder.ColorIndex);
        Assert.Equal(RtfParagraphBorderStyle.Dotted, readBoxed.BottomBorder.Style);
        Assert.Equal(RtfParagraphBorderStyle.Dashed, readBoxed.RightBorder.Style);

        RtfParagraph readPlain = read.Document.Paragraphs[1];
        Assert.Null(readPlain.BackgroundColorIndex);
        Assert.False(readPlain.TopBorder.HasAnyValue);
        Assert.False(readPlain.LeftBorder.HasAnyValue);
        Assert.False(readPlain.BottomBorder.HasAnyValue);
        Assert.False(readPlain.RightBorder.HasAnyValue);
    }

    [Fact]
    public void Write_And_Read_Paragraph_Shading_Patterns_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        int fill = document.AddColor(0xE6, 0xF2, 0xFF);
        int foreground = document.AddColor(0x44, 0x72, 0xC4);
        RtfParagraph shaded = document.AddParagraph("Pattern");
        shaded.Shading(fill, foregroundColorIndex: foreground, patternPercent: 3750, pattern: RtfShadingPattern.DarkForwardDiagonal);
        document.AddParagraph("Plain");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        RtfReadResult read = RtfDocument.Parse(rtf);

        Assert.Contains(@"\cbpat1\cfpat2\shading3750\bgdkfdiag", rtf, StringComparison.Ordinal);
        RtfParagraph readShaded = read.Document.Paragraphs[0];
        Assert.Equal(fill, readShaded.BackgroundColorIndex);
        Assert.Equal(foreground, readShaded.ShadingForegroundColorIndex);
        Assert.Equal(3750, readShaded.ShadingPatternPercent);
        Assert.Equal(RtfShadingPattern.DarkForwardDiagonal, readShaded.ShadingPattern);

        RtfParagraph readPlain = read.Document.Paragraphs[1];
        Assert.Null(readPlain.BackgroundColorIndex);
        Assert.Null(readPlain.ShadingForegroundColorIndex);
        Assert.Null(readPlain.ShadingPatternPercent);
        Assert.Equal(RtfShadingPattern.None, readPlain.ShadingPattern);
    }

    [Fact]
    public void Read_Binds_Paragraph_Shading_Patterns_Losslessly() {
        const string rtf = @"{\rtf1\ansi{\colortbl;\red230\green242\blue255;\red68\green114\blue196;}\pard\cbpat1\cfpat2\shading6250\bgdcross Pattern\par}";

        RtfReadResult result = RtfDocument.Parse(rtf);

        Assert.Equal(rtf, result.ToRtfLossless());
        RtfParagraph paragraph = Assert.Single(result.Document.Paragraphs);
        Assert.Equal("Pattern", paragraph.ToPlainText());
        Assert.Equal(1, paragraph.BackgroundColorIndex);
        Assert.Equal(2, paragraph.ShadingForegroundColorIndex);
        Assert.Equal(6250, paragraph.ShadingPatternPercent);
        Assert.Equal(RtfShadingPattern.DiagonalCross, paragraph.ShadingPattern);
    }

    [Fact]
    public void Word_To_Rtf_Bridge_Carries_Paragraph_Shading_And_Borders() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("Boxed");
        paragraph.ShadingFillColor = OfficeColor.Parse("E6F2FF");
        paragraph.Borders.TopStyle = WordBorderStyle.Single;
        paragraph.Borders.TopSize = OfficeLength.Points(1.5);
        paragraph.Borders.TopColor = OfficeColor.Parse("4472C4");
        paragraph.Borders.LeftStyle = WordBorderStyle.Double;
        paragraph.Borders.LeftSize = OfficeLength.Points(1);
        paragraph.Borders.LeftColor = OfficeColor.Parse("00AA55");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Equal("#E6F2FF", rtfDocument.GetColor(rtfParagraph.BackgroundColorIndex!.Value)!.ToString());
        Assert.Equal(RtfParagraphBorderStyle.Single, rtfParagraph.TopBorder.Style);
        Assert.Equal(OfficeLength.Points(1.5), rtfParagraph.TopBorder.Width);
        Assert.Equal("#4472C4", rtfDocument.GetColor(rtfParagraph.TopBorder.ColorIndex!.Value)!.ToString());
        Assert.Equal(RtfParagraphBorderStyle.Double, rtfParagraph.LeftBorder.Style);
        Assert.Equal(OfficeLength.Points(1), rtfParagraph.LeftBorder.Width);
        Assert.Equal("#00AA55", rtfDocument.GetColor(rtfParagraph.LeftBorder.ColorIndex!.Value)!.ToString());
        Assert.Contains($@"\cbpat{rtfParagraph.BackgroundColorIndex}", rtf, StringComparison.Ordinal);
        Assert.Contains($@"\brdrt\brdrs\brdrw30\brdrcf{rtfParagraph.TopBorder.ColorIndex}", rtf, StringComparison.Ordinal);
        Assert.Contains($@"\brdrl\brdrdb\brdrw20\brdrcf{rtfParagraph.LeftBorder.ColorIndex}", rtf, StringComparison.Ordinal);

        WordParagraph roundTripParagraph = Assert.Single(roundTrip.Paragraphs);
        Assert.Equal(OfficeColor.Parse("E6F2FF"), roundTripParagraph.ShadingFillColor);
        Assert.Equal(WordBorderStyle.Single, roundTripParagraph.Borders.TopStyle);
        Assert.Equal(OfficeLength.Points(1.5), roundTripParagraph.Borders.TopSize);
        Assert.Equal(OfficeColor.Parse("4472C4"), roundTripParagraph.Borders.TopColor);
        Assert.Equal(WordBorderStyle.Double, roundTripParagraph.Borders.LeftStyle);
        Assert.Equal(OfficeLength.Points(1), roundTripParagraph.Borders.LeftSize);
        Assert.Equal(OfficeColor.Parse("00AA55"), roundTripParagraph.Borders.LeftColor);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Applies_Paragraph_Shading_And_Borders() {
        RtfDocument document = RtfDocument.Create();
        int fill = document.AddColor(0xE6, 0xF2, 0xFF);
        int topColor = document.AddColor(0x44, 0x72, 0xC4);
        int leftColor = document.AddColor(0x00, 0xAA, 0x55);
        RtfParagraph paragraph = document.AddParagraph("Boxed");
        paragraph.BackgroundColor(fill)
            .Border(RtfParagraphBorderSide.Top, RtfParagraphBorderStyle.Single, width: OfficeLength.Points(1.5), colorIndex: topColor)
            .Border(RtfParagraphBorderSide.Left, RtfParagraphBorderStyle.Double, width: OfficeLength.Points(1), colorIndex: leftColor);

        using WordDocument word = document.ToWord();

        WordParagraph wordParagraph = Assert.Single(word.Paragraphs);
        Assert.Equal(OfficeColor.Parse("E6F2FF"), wordParagraph.ShadingFillColor);
        Assert.Equal(WordBorderStyle.Single, wordParagraph.Borders.TopStyle);
        Assert.Equal(OfficeLength.Points(1.5), wordParagraph.Borders.TopSize);
        Assert.Equal(OfficeColor.Parse("4472C4"), wordParagraph.Borders.TopColor);
        Assert.Equal(WordBorderStyle.Double, wordParagraph.Borders.LeftStyle);
        Assert.Equal(OfficeLength.Points(1), wordParagraph.Borders.LeftSize);
        Assert.Equal(OfficeColor.Parse("00AA55"), wordParagraph.Borders.LeftColor);
    }

    [Fact]
    public void Word_To_Rtf_Bridge_Carries_Paragraph_Shading_Pattern_And_Foreground() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("Pattern");
        paragraph.ShadingFillColor = OfficeColor.Parse("E6F2FF");
        paragraph.ShadingPattern = WordShadingPattern.Percent37;
        paragraph.Edit(xml => xml.ParagraphProperties!.Shading!.Color = "4472C4");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Equal("#E6F2FF", rtfDocument.GetColor(rtfParagraph.BackgroundColorIndex!.Value)!.ToString());
        Assert.Equal("#4472C4", rtfDocument.GetColor(rtfParagraph.ShadingForegroundColorIndex!.Value)!.ToString());
        Assert.Equal(3750, rtfParagraph.ShadingPatternPercent);
        Assert.Equal(RtfShadingPattern.None, rtfParagraph.ShadingPattern);
        Assert.Contains($@"\cbpat{rtfParagraph.BackgroundColorIndex}\cfpat{rtfParagraph.ShadingForegroundColorIndex}\shading3750", rtf, StringComparison.Ordinal);

        WordParagraph roundTripParagraph = Assert.Single(roundTrip.Paragraphs);
        Assert.Equal(OfficeColor.Parse("E6F2FF"), roundTripParagraph.ShadingFillColor);
        Assert.Equal("4472C4", roundTripParagraph.Xml().ParagraphProperties?.Shading?.Color?.Value);
        Assert.Equal(WordShadingPattern.Percent37, roundTripParagraph.ShadingPattern);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Applies_Paragraph_Shading_Pattern_And_Foreground() {
        RtfDocument document = RtfDocument.Create();
        int fill = document.AddColor(0xE6, 0xF2, 0xFF);
        int foreground = document.AddColor(0x44, 0x72, 0xC4);
        RtfParagraph paragraph = document.AddParagraph("Pattern");
        paragraph.Shading(fill, foregroundColorIndex: foreground, pattern: RtfShadingPattern.DarkForwardDiagonal);

        using WordDocument word = document.ToWord();

        WordParagraph wordParagraph = Assert.Single(word.Paragraphs);
        Assert.Equal(OfficeColor.Parse("E6F2FF"), wordParagraph.ShadingFillColor);
        Assert.Equal("4472C4", wordParagraph.Xml().ParagraphProperties?.Shading?.Color?.Value);
        Assert.Equal(WordShadingPattern.DiagonalStripe, wordParagraph.ShadingPattern);
    }
}
