using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfTextDecodingRegressionTests {
    [Fact]
    public void Picture_Paragraph_Terminator_Does_Not_Consume_A_Subsequent_Empty_Paragraph() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\pict\pngblip 89504e47}\par\par End\par}").Document;
        Assert.IsType<RtfImage>(document.Blocks[0]);
        Assert.Equal(new[] { "", "End" }, document.Paragraphs.Select(paragraph => paragraph.ToPlainText()));
    }

    public static IEnumerable<object[]> TextCases() {
        yield return new object[] { @"{\rtf1\ansi\uc1 \u945\{X\par}", "αX" };
        yield return new object[] { @"{\rtf1\ansi\uc1 \u945\emdash X\par}", "αX" };
        yield return new object[] { @"{\rtf1\ansi\uc1 \u945{\b X}Y\par}", "αXY" };
        yield return new object[] { "{\\rtf1\\ansi Hello\r\nWorld\\par}", "HelloWorld" };
        yield return new object[] {
            @"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fcharset0 Arial;}{\f1\fcharset204 Arial;}}\f1\'c0\par\pard\'c1\par}",
            "А|Б"
        };
        yield return new object[] { @"{\rtf1\ansi\ansicpg932 " + "\u0082" + @"\'a0\par}", "あ" };
        yield return new object[] { @"{\rtf1\ansi\ansicpg932 \'82" + "\u00a0" + @"\par}", "あ" };
        yield return new object[] { @"{\rtf1\ansi\uc2 \u945\'61\'62X\par}", "αX" };
        // Single-byte pages outside Windows ANSI: DOS Cyrillic, KOI8-R, ISO-8859-2 and Mac Cyrillic.
        yield return new object[] { @"{\rtf1\ansi\ansicpg866 \'8f\'e0\'a8\'a2\'a5\'e2\par}", "Привет" };
        yield return new object[] { @"{\rtf1\ansi\ansicpg20866 \'f0\'d2\'c9\'d7\'c5\'d4\par}", "Привет" };
        yield return new object[] { @"{\rtf1\ansi\ansicpg28592 \'a3\'f3d\'bc\par}", "Łódź" };
        yield return new object[] { @"{\rtf1\ansi\ansicpg10007 \'8f\'f0\'e8\'e2\'e5\'f2\par}", "Привет" };
    }

    [Theory]
    [MemberData(nameof(TextCases))]
    public void Read_Decodes_Source_Controls_And_Byte_Forms_Consistently(string rtf, string expected) {
        RtfDocument document = RtfDocument.Parse(rtf).Document;
        Assert.Equal(expected, string.Join("|", document.Paragraphs.Select(paragraph => paragraph.ToPlainText())));
        RtfDocument normalized = RtfDocument.Parse(document.ToRtf().Value).Document;
        Assert.Equal(expected, string.Join("|", normalized.Paragraphs.Select(paragraph => paragraph.ToPlainText())));
    }

    [Fact]
    public void Read_Decodes_Font_Names_With_Their_Own_Charset() {
        // Word on Western Windows declares \ansicpg1252 and writes each font name in that font's charset.
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fcharset0 Arial;}" +
            @"{\f1\fcharset128 \'82\'6c\'82\'72 \'96\'be\'92\'a9;}{\f2\fcharset204 \'d2\'e5\'f1\'f2;}}\f0 A\par}").Document;

        Assert.Equal(new[] { "Arial", "ＭＳ 明朝", "Тест" }, document.Fonts.Select(font => font.Name));
    }

    [Fact]
    public void Read_Decodes_Font_Names_With_Escaped_Trail_Bytes_And_Johab_Hanja() {
        // 0x83 0x5C is ソ in Shift-JIS, written with the trail byte as an escaped backslash; 0xF1 0x79 is 一 in Johab.
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fcharset128 \'83\\;}" +
            @"{\f1\fcharset130 \'f1\'79;}}\f0 A\par}").Document;

        Assert.Equal(new[] { "ソ", "一" }, document.Fonts.Select(font => font.Name));
    }

    [Fact]
    public void Read_Keeps_Literal_Unicode_Font_Names_In_A_Double_Byte_Charset() {
        // RTF parsed from a string can carry the name as Unicode characters rather than code-page bytes.
        RtfDocument document = RtfDocument.Parse("{\\rtf1\\ansi\\ansicpg1252{\\fonttbl{\\f0\\fcharset128 明朝;}}\\f0 A\\par}").Document;

        Assert.Equal("明朝", Assert.Single(document.Fonts).Name);
    }

    [Fact]
    public void Read_Decodes_Body_Text_Whose_Trail_Byte_Is_An_Escaped_Backslash() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi\ansicpg932 A\'83\\B\par}").Document;

        Assert.Equal("AソB", Assert.Single(document.Paragraphs).ToPlainText());
    }

    [Fact]
    public void Read_Preserves_Explicit_Empty_Paragraphs_Without_An_Eof_Paragraph() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi A\par\par B\par}").Document;
        Assert.Equal(new[] { "A", "", "B" }, document.Paragraphs.Select(paragraph => paragraph.ToPlainText()));
        RtfDocument normalized = RtfDocument.Parse(document.ToRtf().Value).Document;
        Assert.Equal(new[] { "A", "", "B" }, normalized.Paragraphs.Select(paragraph => paragraph.ToPlainText()));
    }

    [Fact]
    public void Read_Finalizes_Last_Paragraph_With_Active_Formatting() {
        RtfParagraph paragraph = Assert.Single(RtfDocument.Parse(@"{\rtf1\ansi\pard\qc\li720 Center}").Document.Paragraphs);
        Assert.Equal("Center", paragraph.ToPlainText());
        Assert.Equal(RtfTextAlignment.Center, paragraph.Alignment);
        Assert.Equal(720, paragraph.LeftIndentTwips);
    }

    [Theory]
    [InlineData(@"{\rtf1\ansi{\info{\title \uc1\u945\{X}}Body\par}", "αX")]
    [InlineData(@"{\rtf1\ansi{\info{\title \uc1\u945{\b X}Y}}Body\par}", "αXY")]
    [InlineData("{\\rtf1\\ansi{\\info{\\title Hello\r\nWorld}}Body\\par}", "HelloWorld")]
    public void Read_Metadata_Uses_The_Same_Fallback_And_Trivia_Rules(string rtf, string expected) {
        Assert.Equal(expected, RtfDocument.Parse(rtf).Document.Properties.Title);
    }
}
