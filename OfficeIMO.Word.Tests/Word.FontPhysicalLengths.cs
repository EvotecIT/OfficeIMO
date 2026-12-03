using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordFontPhysicalLengthsTests {
    [Fact]
    public void ParagraphFontRoundsToNativeHalfPointsAndNullRemovesTheOverride() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Native font size");
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(10.25);
        Assert.Equal("21", paragraph.RunXml()!.RunProperties!.FontSize!.Val!.Value);
        using var stream = new MemoryStream(document.ToBytes());
        using WordDocument reopened = WordDocument.Load(stream);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(10.5), reopened.Paragraphs[0].FontSize);
        reopened.Paragraphs[0].FontSize = null;
        using var clearedStream = new MemoryStream(reopened.ToBytes());
        using WordDocument cleared = WordDocument.Load(clearedStream);
        Assert.Null(cleared.Paragraphs[0].FontSize);
        Assert.Null(cleared.Paragraphs[0].RunXml()!.RunProperties?.FontSize);
    }

    [Fact]
    public void ParagraphStyleWritesNativeTwipsAndHalfPointsAndReadsThemAsLengths() {
        using WordDocument document = WordDocument.Create();
        WordStyle style = document.Styles.AddParagraphStyle("PhysicalStyle");
        style.FontSize = global::OfficeIMO.OfficeLength.Points(11.25);
        style.IndentationBefore = global::OfficeIMO.OfficeLength.Points(-1.03);
        style.LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(2.03);
        style.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        var native = style.Node;
        Assert.Equal("23", native.WChild("rPr").WChild("sz").WVal());
        Assert.Equal("-21", native.WChild("pPr").WChild("ind").WAttr("left"));
        Assert.Equal("41", native.WChild("pPr").WChild("spacing").WAttr("before"));
        Assert.Equal("0", native.WChild("pPr").WChild("spacing").WAttr("after"));
        document.AddParagraph("Styled text").SetStyle(style);
        using var stream = new MemoryStream(document.ToBytes());
        using WordDocument reopened = WordDocument.Load(stream);
        WordStyle readback = reopened.Styles["PhysicalStyle"];
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(11.5), readback.FontSize);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(-1.05), readback.IndentationBefore);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(2.05), readback.LineSpacingBefore);
        Assert.Equal(global::OfficeIMO.OfficeLength.Zero, readback.LineSpacingAfter);
    }
}
