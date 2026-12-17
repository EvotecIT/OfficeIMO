using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfCharacterFormattingTests {
    [Fact]
    public void NamedFrameAndDistributedAlignmentSurviveWordAndRtf() {
        using var word = WordDocument.Create();
        var paragraph = word.AddParagraph();
        paragraph.Alignment = OfficeAlignment.Distribute;
        paragraph.AddHyperlink("Link", new Uri("https://example.org/")).TargetFrame = "reportPane";
        var document = word.ToRtf();
        document.AddStyle(71, "Distributed").ParagraphAlignment = OfficeAlignment.Distribute;
        var parsed = RtfDocument.Parse(document.ToRtf());
        Assert.Equal(OfficeAlignment.Distribute, parsed.Styles.Single(s => s.Name == "Distributed").ParagraphAlignment);
        using var reopened = parsed.ToWord();
        Assert.Equal("reportPane", Assert.Single(reopened.Hyperlinks).TargetFrame);
        Assert.Equal(OfficeAlignment.Distribute, reopened.Paragraphs.First().Alignment);
    }

    [Theory]
    [InlineData(RtfTextDirection.RightToLeft, OfficeAlignment.Left)]
    [InlineData(RtfTextDirection.LeftToRight, OfficeAlignment.Right)]
    public void LogicalEndResolvesAgainstInheritedDirection(RtfTextDirection direction, OfficeAlignment expected) {
        var document = RtfDocument.Create();
        document.AddStyle(12, "Direction").ParagraphDirection = direction;
        var paragraph = document.AddParagraph("Example");
        paragraph.StyleId = 12;
        paragraph.Alignment = OfficeAlignment.End;
        Assert.Equal(expected, RtfDocument.Parse(document.ToRtf()).Paragraphs.Single().Alignment);

        var overridden = document.AddParagraph("Override");
        overridden.StyleId = 12;
        overridden.Alignment = OfficeAlignment.End;
        overridden.Direction = RtfTextDirection.LeftToRight;
        using var word = document.ToWord();
        var converted = word.ToRtf();
        var inherited = converted.Paragraphs[0];
        Assert.Null(inherited.Direction);
        Assert.Equal(direction, converted.Styles.Single(s => s.Id == inherited.StyleId && s.Kind == RtfStyleKind.Paragraph).ParagraphDirection);
        Assert.Equal(RtfTextDirection.LeftToRight, converted.Paragraphs[1].Direction);
        var parsed = RtfDocument.Parse(converted.ToRtf());
        Assert.Equal(expected, parsed.Paragraphs[0].Alignment);
        Assert.Equal(OfficeAlignment.Right, parsed.Paragraphs[1].Alignment);
    }

    [Fact]
    public void SignedRtfLineMultipleKeepsItsMagnitudeInWord() {
        var document = RtfDocument.Parse(@"{\rtf1\ansi\sl-360\slmult1 Example\par}");
        using var word = document.ToWord();
        Assert.Equal(OfficeLineSpacing.Multiple(1.5), word.Paragraphs.First().LineSpacing);
    }

    [Fact]
    public void DecorationAndThemeColorsSurviveRunEdits() {
        var document = RtfDocument.Create();
        document.ApplyTheme(OfficeTheme.Classic);
        var run = document.AddParagraph().AddText("Text").UnderlineStyle(OfficeTextDecorationStyle.Double).Underline()
            .Strikethrough().StrikethroughStyle(OfficeTextDecorationStyle.Double);
        run.Color = OfficeColor.Accent2;
        Assert.Throws<ArgumentOutOfRangeException>(() => run.UnderlineStyle = OfficeTextDecorationStyle.SingleAccounting);
        var style = document.AddStyle(5, "Underline");
        Assert.Throws<ArgumentOutOfRangeException>(() => style.UnderlineStyle = (OfficeTextDecorationStyle)100);
        var parsed = RtfDocument.Parse(document.ToRtf()).Paragraphs.Single().Runs.Single();
        Assert.Equal(OfficeTextDecorationStyle.Double, parsed.UnderlineStyle);
        Assert.True(parsed.Strikethrough);
        Assert.Equal(OfficeTextDecorationStyle.Double, parsed.StrikethroughStyle);
        Assert.Equal(OfficeColor.Accent2.Resolve(OfficeTheme.Classic), parsed.Color);
    }

    [Theory]
    [InlineData(@"\ul", OfficeTextDecorationStyle.Single)]
    [InlineData(@"\ulw", OfficeTextDecorationStyle.Words)]
    [InlineData(@"\uldb", OfficeTextDecorationStyle.Double)]
    [InlineData(@"\uld", OfficeTextDecorationStyle.Dotted)]
    [InlineData(@"\uldash", OfficeTextDecorationStyle.Dashed)]
    [InlineData(@"\uldashd", OfficeTextDecorationStyle.DotDash)]
    [InlineData(@"\uldashdd", OfficeTextDecorationStyle.DotDotDash)]
    [InlineData(@"\ulth", OfficeTextDecorationStyle.Thick)]
    [InlineData(@"\ulthd", OfficeTextDecorationStyle.DottedHeavy)]
    [InlineData(@"\ulthdash", OfficeTextDecorationStyle.DashedHeavy)]
    [InlineData(@"\ulthdashd", OfficeTextDecorationStyle.DotDashHeavy)]
    [InlineData(@"\ulthdashdd", OfficeTextDecorationStyle.DotDotDashHeavy)]
    [InlineData(@"\ulwave", OfficeTextDecorationStyle.Wavy)]
    [InlineData(@"\ulhwave", OfficeTextDecorationStyle.WavyHeavy)]
    [InlineData(@"\uldbwave", OfficeTextDecorationStyle.WavyDouble)]
    [InlineData(@"\ulldash", OfficeTextDecorationStyle.DashedLong)]
    [InlineData(@"\ulthldash", OfficeTextDecorationStyle.DashedLongHeavy)]
    public void Read_Binds_Rich_Underline_Styles(string control, OfficeTextDecorationStyle expectedStyle) {
        string rtf = $@"{{\rtf1\ansi\pard {control} Text\ulnone plain\par}}";

        RtfDocument result = RtfDocument.Parse(rtf);

        RtfParagraph paragraph = Assert.Single(result.Paragraphs);
        Assert.Contains(paragraph.Runs, run => run.Text == "Text" && run.UnderlineStyle == expectedStyle);
        RtfRun plain = paragraph.Runs.Single(run => run.Text == "plain");
        Assert.Equal(OfficeTextDecorationStyle.None, plain.UnderlineStyle);
        Assert.False(plain.Underline);
    }

    [Theory]
    [InlineData(@"\ul", OfficeTextDecorationStyle.Single)]
    [InlineData(@"\ulw", OfficeTextDecorationStyle.Words)]
    [InlineData(@"\uldb", OfficeTextDecorationStyle.Double)]
    [InlineData(@"\uld", OfficeTextDecorationStyle.Dotted)]
    [InlineData(@"\uldash", OfficeTextDecorationStyle.Dashed)]
    [InlineData(@"\uldashd", OfficeTextDecorationStyle.DotDash)]
    [InlineData(@"\uldashdd", OfficeTextDecorationStyle.DotDotDash)]
    [InlineData(@"\ulth", OfficeTextDecorationStyle.Thick)]
    [InlineData(@"\ulthd", OfficeTextDecorationStyle.DottedHeavy)]
    [InlineData(@"\ulthdash", OfficeTextDecorationStyle.DashedHeavy)]
    [InlineData(@"\ulthdashd", OfficeTextDecorationStyle.DotDashHeavy)]
    [InlineData(@"\ulthdashdd", OfficeTextDecorationStyle.DotDotDashHeavy)]
    [InlineData(@"\ulwave", OfficeTextDecorationStyle.Wavy)]
    [InlineData(@"\ulhwave", OfficeTextDecorationStyle.WavyHeavy)]
    [InlineData(@"\uldbwave", OfficeTextDecorationStyle.WavyDouble)]
    [InlineData(@"\ulldash", OfficeTextDecorationStyle.DashedLong)]
    [InlineData(@"\ulthldash", OfficeTextDecorationStyle.DashedLongHeavy)]
    public void Write_Emits_Rich_Underline_Styles(string expectedControl, OfficeTextDecorationStyle style) {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph().AddText("Text").UnderlineStyle(style);

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Contains(expectedControl + " Text", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ulnone", rtf, StringComparison.Ordinal);
        RtfRun run = Assert.Single(Assert.Single(result.Paragraphs).Runs, item => item.Text == "Text");
        Assert.Equal(style, run.UnderlineStyle);
    }

    [Fact]
    public void Write_And_Read_Underline_Color_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        int red = document.AddColor(255, 0, 0);
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("Styled").UnderlineStyle(OfficeTextDecorationStyle.Double).UnderlineColor(red);
        paragraph.AddText(" Plain");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Contains(@"\uldb", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ulc1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ulnone", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ulc0", rtf, StringComparison.Ordinal);

        RtfParagraph readParagraph = Assert.Single(result.Paragraphs);
        RtfRun styled = readParagraph.Runs.Single(run => run.Text == "Styled");
        Assert.Equal(OfficeTextDecorationStyle.Double, styled.UnderlineStyle);
        Assert.Equal(red, styled.UnderlineColorIndex);
        RtfRun plain = readParagraph.Runs.Single(run => run.Text == " Plain");
        Assert.Equal(OfficeTextDecorationStyle.None, plain.UnderlineStyle);
        Assert.Null(plain.UnderlineColorIndex);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Rich_Underline_Style_And_Color() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        WordParagraph styled = paragraph.AddText("Styled").UnderlineStyle(OfficeTextDecorationStyle.WavyDouble);
        styled.EditRun(xml => xml.RunProperties!.Underline!.Color = "4472C4");
        paragraph.AddText("Plain");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfRun rtfRun = Assert.Single(Assert.Single(rtfDocument.Paragraphs).Runs, run => run.Text == "Styled");
        Assert.Equal(OfficeTextDecorationStyle.WavyDouble, rtfRun.UnderlineStyle);
        Assert.Equal("#4472C4", rtfDocument.GetColor(rtfRun.UnderlineColorIndex!.Value)!.ToString());
        Assert.Contains(@"\uldbwave", rtf, StringComparison.Ordinal);
        Assert.Contains($@"\ulc{rtfRun.UnderlineColorIndex}", rtf, StringComparison.Ordinal);
        WordParagraph roundTripRun = Assert.Single(roundTrip.Paragraphs, run => run.Text == "Styled");
        Assert.Equal(OfficeTextDecorationStyle.WavyDouble, roundTripRun.UnderlineStyle);
        Assert.Equal("4472C4", roundTripRun.RunXml().RunProperties?.Underline?.Color?.Value);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Rich_Underline_Style_And_Color() {
        RtfDocument rtfDocument = RtfDocument.Create();
        int colorId = rtfDocument.AddColor(0x44, 0x72, 0xC4);
        RtfParagraph paragraph = rtfDocument.AddParagraph();
        paragraph.AddText("Styled").UnderlineStyle(OfficeTextDecorationStyle.DotDotDashHeavy).UnderlineColor(colorId);
        paragraph.AddText("Plain");

        using WordDocument word = rtfDocument.ToWord();

        WordParagraph styled = Assert.Single(word.Paragraphs, run => run.Text == "Styled");
        Assert.Equal(OfficeTextDecorationStyle.DotDotDashHeavy, styled.UnderlineStyle);
        Assert.Equal("4472C4", styled.RunXml().RunProperties?.Underline?.Color?.Value);
        WordParagraph plain = Assert.Single(word.Paragraphs, run => run.Text == "Plain");
        Assert.False(plain.Underline);
        Assert.Null(plain.RunXml().RunProperties?.Underline?.Color?.Value);
    }

    [Fact]
    public void Read_Binds_Character_Shading_And_Border_Without_Leaking() {
        const string rtf = @"{\rtf1\ansi{\colortbl;\red230\green242\blue255;\red68\green114\blue196;}\pard \chcbpat1\chcfpat2\chshdng3750\chbgdkfdiag\chbrdr\brdrdb\brdrw12\brdrcf2 Styled\plain Plain\par}";

        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Equal(rtf, result.ToRtf(new RtfSaveOptions { PreserveSource = true }));
        RtfParagraph paragraph = Assert.Single(result.Paragraphs);
        RtfRun styled = paragraph.Runs.Single(run => run.Text == "Styled");
        Assert.Equal(1, styled.CharacterBackgroundColorIndex);
        Assert.Equal(2, styled.CharacterShadingForegroundColorIndex);
        Assert.Equal(3750, styled.CharacterShadingPatternPercent);
        Assert.Equal(RtfShadingPattern.DarkForwardDiagonal, styled.CharacterShadingPattern);
        Assert.Equal(RtfBorderStyle.Double, styled.CharacterBorder.Style);
        Assert.Equal(OfficeLength.Points(0.6), styled.CharacterBorder.Width);
        Assert.Equal(2, styled.CharacterBorder.ColorIndex);

        RtfRun plain = paragraph.Runs.Single(run => run.Text == "Plain");
        Assert.Null(plain.CharacterBackgroundColorIndex);
        Assert.Null(plain.CharacterShadingForegroundColorIndex);
        Assert.Null(plain.CharacterShadingPatternPercent);
        Assert.Equal(RtfShadingPattern.None, plain.CharacterShadingPattern);
        Assert.False(plain.CharacterBorder.HasAnyValue);
    }

    [Fact]
    public void Write_And_Read_Character_Shading_And_Border_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        int fill = document.AddColor(0xE6, 0xF2, 0xFF);
        int foreground = document.AddColor(0x44, 0x72, 0xC4);
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("Styled")
            .CharacterShading(fill, foregroundColorIndex: foreground, patternPercent: 6250, pattern: RtfShadingPattern.DarkDiagonalCross)
            .CharacterBorder(RtfBorderStyle.Dashed, width: OfficeLength.Points(0.7), colorIndex: foreground);
        paragraph.AddText(" Plain");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Contains(@"\chcbpat1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\chcfpat2", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\chshdng6250", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\chbgdkdcross", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\chbrdr\brdrdash\brdrw14\brdrcf2", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\plain  Plain", rtf, StringComparison.Ordinal);

        RtfParagraph readParagraph = Assert.Single(result.Paragraphs);
        RtfRun styled = readParagraph.Runs.Single(run => run.Text == "Styled");
        Assert.Equal(fill, styled.CharacterBackgroundColorIndex);
        Assert.Equal(foreground, styled.CharacterShadingForegroundColorIndex);
        Assert.Equal(6250, styled.CharacterShadingPatternPercent);
        Assert.Equal(RtfShadingPattern.DarkDiagonalCross, styled.CharacterShadingPattern);
        Assert.Equal(RtfBorderStyle.Dashed, styled.CharacterBorder.Style);
        Assert.Equal(OfficeLength.Points(0.7), styled.CharacterBorder.Width);
        Assert.Equal(foreground, styled.CharacterBorder.ColorIndex);

        RtfRun plain = readParagraph.Runs.Single(run => run.Text == " Plain");
        Assert.Null(plain.CharacterBackgroundColorIndex);
        Assert.Null(plain.CharacterShadingForegroundColorIndex);
        Assert.Null(plain.CharacterShadingPatternPercent);
        Assert.Equal(RtfShadingPattern.None, plain.CharacterShadingPattern);
        Assert.False(plain.CharacterBorder.HasAnyValue);
    }

    [Fact]
    public void Read_Binds_Character_Spacing_Scale_Kerning_And_Offset() {
        const string rtf = @"{\rtf1\ansi\pard \expndtw40\charscalex80\kerning24\up6 Raised\expndtw0\charscalex100\kerning0\up0 plain \expnd-4 Condensed\par}";

        RtfDocument result = RtfDocument.Parse(rtf);

        RtfParagraph paragraph = Assert.Single(result.Paragraphs);
        RtfRun raised = paragraph.Runs.Single(run => run.Text == "Raised");
        Assert.Equal(40, raised.CharacterSpacingTwips);
        Assert.Equal(80, raised.CharacterScalePercent);
        Assert.Equal(24, raised.KerningHalfPoints);
        Assert.Equal(6, raised.CharacterOffsetHalfPoints);

        RtfRun plain = paragraph.Runs.Single(run => run.Text == "plain ");
        Assert.Null(plain.CharacterSpacingTwips);
        Assert.Null(plain.CharacterScalePercent);
        Assert.Null(plain.KerningHalfPoints);
        Assert.Null(plain.CharacterOffsetHalfPoints);

        RtfRun condensed = paragraph.Runs.Single(run => run.Text == "Condensed");
        Assert.Equal(-20, condensed.CharacterSpacingTwips);
    }

    [Fact]
    public void Write_And_Read_Character_Spacing_Scale_Kerning_And_Offset_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("Raised")
            .CharacterSpacing(OfficeLength.Points(2))
            .CharacterScale(80)
            .Kerning(OfficeLength.Points(12))
            .CharacterOffset(OfficeLength.Points(3));
        paragraph.AddText(" Lowered").CharacterOffset(OfficeLength.Points(-2));
        paragraph.AddText(" plain");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Contains(@"\expndtw40", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\charscalex80", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\kerning24", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\up6", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\dn4", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\expndtw0", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\charscalex100", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\kerning0", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\up0", rtf, StringComparison.Ordinal);

        RtfParagraph readParagraph = Assert.Single(result.Paragraphs);
        RtfRun raised = readParagraph.Runs.Single(run => run.Text == "Raised");
        Assert.Equal(40, raised.CharacterSpacingTwips);
        Assert.Equal(80, raised.CharacterScalePercent);
        Assert.Equal(24, raised.KerningHalfPoints);
        Assert.Equal(6, raised.CharacterOffsetHalfPoints);
        Assert.Equal(-4, readParagraph.Runs.Single(run => run.Text == " Lowered").CharacterOffsetHalfPoints);
        RtfRun plain = readParagraph.Runs.Single(run => run.Text == " plain");
        Assert.Null(plain.CharacterSpacingTwips);
        Assert.Null(plain.CharacterScalePercent);
        Assert.Null(plain.KerningHalfPoints);
        Assert.Null(plain.CharacterOffsetHalfPoints);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Character_Spacing_Scale_Kerning_And_Offset() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        WordParagraph styled = paragraph.AddText("Styled").CharacterSpacing(OfficeLength.Points(2));
        styled.EditRun(xml => xml.RunProperties ??= new RunProperties());
        styled.EditRun(xml => xml.RunProperties.CharacterScale = new CharacterScale { Val = 80 });
        styled.EditRun(xml => xml.RunProperties.Kern = new Kern { Val = 24U });
        styled.EditRun(xml => xml.RunProperties.Position = new Position { Val = "6" });
        paragraph.AddText("Plain");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfRun rtfRun = Assert.Single(Assert.Single(rtfDocument.Paragraphs).Runs, run => run.Text == "Styled");
        Assert.Equal(40, rtfRun.CharacterSpacingTwips);
        Assert.Equal(80, rtfRun.CharacterScalePercent);
        Assert.Equal(24, rtfRun.KerningHalfPoints);
        Assert.Equal(6, rtfRun.CharacterOffsetHalfPoints);
        Assert.Contains(@"\expndtw40", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\charscalex80", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\kerning24", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\up6", rtf, StringComparison.Ordinal);

        WordParagraph roundTripRun = Assert.Single(roundTrip.Paragraphs, run => run.Text == "Styled");
        Assert.Equal(OfficeLength.Emus(40L * 635), roundTripRun.CharacterSpacing);
        Assert.Equal(80, roundTripRun.RunXml().RunProperties?.CharacterScale?.Val?.Value);
        Assert.Equal(24U, roundTripRun.RunXml().RunProperties?.Kern?.Val?.Value);
        Assert.Equal("6", roundTripRun.RunXml().RunProperties?.Position?.Val?.Value);
        WordParagraph plain = Assert.Single(roundTrip.Paragraphs, run => run.Text == "Plain");
        Assert.Null(plain.CharacterSpacing);
        Assert.Null(plain.RunXml().RunProperties?.CharacterScale);
        Assert.Null(plain.RunXml().RunProperties?.Kern);
        Assert.Null(plain.RunXml().RunProperties?.Position);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Character_Spacing_Scale_Kerning_And_Offset() {
        RtfDocument rtfDocument = RtfDocument.Create();
        RtfParagraph paragraph = rtfDocument.AddParagraph();
        paragraph.AddText("Styled")
            .CharacterSpacing(OfficeLength.Points(-1.5))
            .CharacterScale(120)
            .Kerning(OfficeLength.Points(9))
            .CharacterOffset(OfficeLength.Points(-2.5));
        paragraph.AddText("Plain");

        using WordDocument word = rtfDocument.ToWord();

        WordParagraph styled = Assert.Single(word.Paragraphs, run => run.Text == "Styled");
        Assert.Equal(OfficeLength.Emus(-30L * 635), styled.CharacterSpacing);
        Assert.Equal(120, styled.RunXml().RunProperties?.CharacterScale?.Val?.Value);
        Assert.Equal(18U, styled.RunXml().RunProperties?.Kern?.Val?.Value);
        Assert.Equal("-5", styled.RunXml().RunProperties?.Position?.Val?.Value);
        WordParagraph plain = Assert.Single(word.Paragraphs, run => run.Text == "Plain");
        Assert.Null(plain.CharacterSpacing);
        Assert.Null(plain.RunXml().RunProperties?.CharacterScale);
        Assert.Null(plain.RunXml().RunProperties?.Kern);
        Assert.Null(plain.RunXml().RunProperties?.Position);
    }

    [Fact]
    public void Read_Binds_Super_And_Sub_Zero_As_Baseline_Reset() {
        const string rtf = @"{\rtf1\ansi\pard \super Raised\super0 Plain \sub Lowered\sub0 Base\par}";

        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Equal(rtf, result.ToRtf(new RtfSaveOptions { PreserveSource = true }));
        RtfParagraph paragraph = Assert.Single(result.Paragraphs);
        Assert.Equal(RtfVerticalPosition.Superscript, paragraph.Runs.Single(run => run.Text == "Raised").VerticalPosition);
        Assert.Equal(RtfVerticalPosition.Baseline, paragraph.Runs.Single(run => run.Text == "Plain ").VerticalPosition);
        Assert.Equal(RtfVerticalPosition.Subscript, paragraph.Runs.Single(run => run.Text == "Lowered").VerticalPosition);
        Assert.Equal(RtfVerticalPosition.Baseline, paragraph.Runs.Single(run => run.Text == "Base").VerticalPosition);
    }

    [Fact]
    public void Write_And_Read_Default_And_Run_Language_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        document.Settings.DefaultLanguage(1045);
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("Default ");
        paragraph.AddText("English").Language(1033);
        paragraph.AddText(" Polish");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Contains(@"\lang1033 English", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\lang1045  Polish", rtf, StringComparison.Ordinal);
        Assert.Equal(1045, result.Settings.DefaultLanguageId);

        RtfParagraph readParagraph = Assert.Single(result.Paragraphs);
        Assert.Equal(1045, readParagraph.Runs.Single(run => run.Text == "Default ").LanguageId);
        Assert.Equal(1033, readParagraph.Runs.Single(run => run.Text == "English").LanguageId);
        Assert.Equal(1045, readParagraph.Runs.Single(run => run.Text == " Polish").LanguageId);
    }

    [Fact]
    public void Read_Binds_Default_And_Run_Language() {
        const string rtf = @"{\rtf1\ansi\deff0\deflang1045\pard Default \lang1033 English\lang1045 Polish\par}";

        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Equal(rtf, result.ToRtf(new RtfSaveOptions { PreserveSource = true }));
        Assert.Equal(1045, result.Settings.DefaultLanguageId);
        RtfParagraph paragraph = Assert.Single(result.Paragraphs);
        Assert.Equal(1045, paragraph.Runs.Single(run => run.Text == "Default ").LanguageId);
        Assert.Equal(1033, paragraph.Runs.Single(run => run.Text == "English").LanguageId);
        Assert.Equal(1045, paragraph.Runs.Single(run => run.Text == "Polish").LanguageId);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Default_And_Run_Language() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        WordParagraph polish = paragraph.AddText("Polish");
        polish.EditRun(xml => xml.RunProperties ??= new RunProperties());
        polish.EditRun(xml => xml.RunProperties.Languages = new Languages { Val = "pl-PL" });
        paragraph.AddText("Default");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        Assert.Equal(1033, rtfDocument.Settings.DefaultLanguageId);
        RtfRun rtfRun = Assert.Single(Assert.Single(rtfDocument.Paragraphs).Runs, run => run.Text == "Polish");
        Assert.Equal(1045, rtfRun.LanguageId);
        Assert.Contains(@"\deflang1033", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\lang1045 Polish", rtf, StringComparison.Ordinal);

        WordParagraph roundTripRun = Assert.Single(roundTrip.Paragraphs, run => run.Text == "Polish");
        Assert.Equal("pl-PL", roundTripRun.RunXml().RunProperties?.Languages?.Val?.Value);
        Assert.Equal("en-US", GetDefaultWordLanguage(roundTrip));
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Default_And_Run_Language() {
        RtfDocument rtfDocument = RtfDocument.Create();
        rtfDocument.Settings.DefaultLanguage(1045);
        RtfParagraph paragraph = rtfDocument.AddParagraph();
        paragraph.AddText("Default");
        paragraph.AddText(" English").Language(1033);

        using WordDocument word = rtfDocument.ToWord();

        Assert.Equal("pl-PL", GetDefaultWordLanguage(word));
        WordParagraph english = Assert.Single(word.Paragraphs, run => run.Text == " English");
        Assert.Equal("en-US", english.RunXml().RunProperties?.Languages?.Val?.Value);
    }

    [Fact]
    public void Read_Binds_Run_Direction_Controls_Without_Leaking() {
        const string rtf = @"{\rtf1\ansi\pard \rtlch RTL\ltrch LTR\plain Plain\par}";

        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Equal(rtf, result.ToRtf(new RtfSaveOptions { PreserveSource = true }));
        RtfParagraph paragraph = Assert.Single(result.Paragraphs);
        Assert.Equal(RtfTextDirection.RightToLeft, paragraph.Runs.Single(run => run.Text == "RTL").Direction);
        Assert.Equal(RtfTextDirection.LeftToRight, paragraph.Runs.Single(run => run.Text == "LTR").Direction);
        Assert.Null(paragraph.Runs.Single(run => run.Text == "Plain").Direction);
    }

    [Fact]
    public void Write_And_Read_Run_Direction_Controls_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("RTL").Direction(RtfTextDirection.RightToLeft);
        paragraph.AddText("LTR").Direction(RtfTextDirection.LeftToRight);
        paragraph.AddText("Plain");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument result = RtfDocument.Parse(rtf);

        Assert.Contains(@"\rtlch RTL", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ltrch LTR", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\plain Plain", rtf, StringComparison.Ordinal);

        RtfParagraph readParagraph = Assert.Single(result.Paragraphs);
        Assert.Equal(RtfTextDirection.RightToLeft, readParagraph.Runs.Single(run => run.Text == "RTL").Direction);
        Assert.Equal(RtfTextDirection.LeftToRight, readParagraph.Runs.Single(run => run.Text == "LTR").Direction);
        Assert.Null(readParagraph.Runs.Single(run => run.Text == "Plain").Direction);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Run_Direction() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        WordParagraph rightToLeft = paragraph.AddText("RTL");
        rightToLeft.EditRun(xml => xml.RunProperties ??= new RunProperties());
        rightToLeft.EditRun(xml => xml.RunProperties.RightToLeftText = new RightToLeftText());
        paragraph.AddText("Plain");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Equal(RtfTextDirection.RightToLeft, rtfParagraph.Runs.Single(run => run.Text == "RTL").Direction);
        Assert.Null(rtfParagraph.Runs.Single(run => run.Text == "Plain").Direction);

        WordParagraph roundTripRtl = Assert.Single(roundTrip.Paragraphs, run => run.Text == "RTL");
        Assert.NotNull(roundTripRtl.RunXml().RunProperties?.RightToLeftText);
        WordParagraph roundTripPlain = Assert.Single(roundTrip.Paragraphs, run => run.Text == "Plain");
        Assert.Null(roundTripPlain.RunXml().RunProperties?.RightToLeftText);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Run_Direction() {
        RtfDocument rtfDocument = RtfDocument.Create();
        RtfParagraph paragraph = rtfDocument.AddParagraph();
        paragraph.AddText("RTL").Direction(RtfTextDirection.RightToLeft);
        paragraph.AddText("Plain");

        using WordDocument word = rtfDocument.ToWord();

        WordParagraph rightToLeft = Assert.Single(word.Paragraphs, run => run.Text == "RTL");
        Assert.NotNull(rightToLeft.RunXml().RunProperties?.RightToLeftText);
        WordParagraph plain = Assert.Single(word.Paragraphs, run => run.Text == "Plain");
        Assert.Null(plain.RunXml().RunProperties?.RightToLeftText);
    }

    private static string? GetDefaultWordLanguage(WordDocument document) {
        return WordPackageXml.OpenSaved(document).MainDocumentPart?
            .StyleDefinitionsPart?
            .Styles?
            .DocDefaults?
            .RunPropertiesDefault?
            .RunPropertiesBaseStyle?
            .Languages?
            .Val?
            .Value;
    }
}
