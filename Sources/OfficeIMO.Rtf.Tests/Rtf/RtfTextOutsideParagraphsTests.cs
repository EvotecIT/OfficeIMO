using OfficeIMO.Html;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Markdown;
using OfficeIMO.Rtf.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class RtfTextOutsideParagraphsTests {
    private const string Shape = @"{\shp{\*\shpinst\shpleft0\shptop0\shpright3000\shpbottom900{\sp{\sn shapeType}{\sv 202}}{\shptxt\pard Boxword\par}}}";

    [Theory]
    [InlineData(@"{\*\do\dobxcolumn\dptxbx{\dptxbxtext\pard Oldword\par}\dpx10\dpy20\dpxsize3000\dpysize900}", "Oldword")]
    [InlineData(@"{\shpgrp{\*\shpinst\shpleft0{\sp{\sn groupLeft}{\sv 0}}" + Shape + @"{\shpgrp{\*\shpinst" + Shape + "}}}}", "BoxwordBoxword")]
    [InlineData(@"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 136}}{\sp{\sn gtextUNICODE}{\sv Artword}}}}", "Artword")]
    [InlineData(@"{\mmath{\*\moMathPara{\*\moMath{\mr x=}{\mf{\mfPr{\mtype bar}}{\mnum{\mr a+b}}{\mden{\mr 2}}}}}{\mmathPict picture}}", "x=(a+b)/2")]
    [InlineData(@"{\*\moMath{\msSup{\me{\mr x}}{\msup{\mr 2}}}{\mrad{\mdeg}{\me{\mr y}}}{\mnary{\mnaryPr{\mchr \u8721?}}{\msub{\mr i}}{\msup{\mr n}}{\me{\mr z}}}}", "x^2√y∑_i^n z")]
    [InlineData(@"{\field{\*\fldinst EQ \\f(a,b+1)\\r(3,x)\\b\\bc\\[(\\s\\up8(c))}{\fldrslt }}", "a/(b+1)3√x[c]")]
    [InlineData(@"{\field{\*\fldinst EQ \\* jc2 \\* ""Font:Arial"" \\* hps10 \\o\\ad(\\s\\up 9(ruby),base)}{\fldrslt }}", "base(ruby)")]
    [InlineData(@"{\field{\*\fldinst FORMDROPDOWN {\*\formfield{\fftype2\ffres25\ffdefres1{\*\ffl One}{\*\ffl Two}}}}{\fldrslt }}", "Two")]
    [InlineData(@"{\field{\*\fldinst EQ \\f(a,b)}{\fldrslt Shown}}", "Shown")]
    public void WordsOutsideParagraphsAreReadOnce(string content, string expected) {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi A " + content + @"\par}");

        string text = string.Concat(document.Blocks.OfType<RtfParagraph>().SelectMany(paragraph => paragraph.Inlines).Select(Text));
        Assert.Equal("A " + expected, text);
        // Written and read again, no text is added.
        RtfDocument reloaded = RtfDocument.Parse(document.ToRtf());
        Assert.Equal(text, string.Concat(reloaded.Blocks.OfType<RtfParagraph>().SelectMany(paragraph => paragraph.Inlines).Select(Text)));

        static string Text(IRtfInline inline) => inline switch {
            RtfRun run => run.Text,
            RtfField field => field.ToPlainText(),
            RtfShape shape => shape.ToPlainText(),
            _ => string.Empty
        };
    }

    [Fact]
    public void AFormFieldKeepsItsChoicesOutOfTheInstruction() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi {\field{\*\fldinst FORMDROPDOWN {\*\formfield{\fftype2\ffres0{\*\ffname Pick}{\*\ffl One}{\*\ffl Two}}}}{\fldrslt }}\par}");
        RtfField field = Assert.IsType<RtfField>(Assert.Single(Assert.IsType<RtfParagraph>(Assert.Single(document.Blocks)).Inlines));
        Assert.Equal("FORMDROPDOWN", field.Instruction);
        Assert.Equal(new[] { "One", "Two" }, field.FormFieldData!.DropDownItems);
        Assert.Equal("Pick", field.FormFieldData.Name);
    }

    [Fact]
    public void APictureIsReadOnceWithItsDescription() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi A{\*\shppict{\pict{\*\picprop{\sp{\sn wzDescription}{\sv Company logo}}}\pngblip 0102}}{\nonshppict{\pict\wmetafile8 0304}}\par}");
        RtfImage image = Assert.Single(Assert.IsType<RtfParagraph>(Assert.Single(document.Blocks)).Inlines.OfType<RtfImage>());
        Assert.Equal(OfficeImageFormat.Png, image.Format);
        Assert.Equal("Company logo", image.AltText);

        // The damaged picture is reported, and the rest of the document still converts.
        OfficeConversionReport? report = null;
        byte[] pdf = document.ToPdf(new RtfPdfExportOptions { OnReport = value => report = value }).ToBytes();
        Assert.NotEmpty(pdf);
        Assert.Contains(report!.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedImage);
    }

    [Fact]
    public void MarkdownKeepsShapesAndCommentsAndHtmlReportsHeaders() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\header Headerword\par}Before" + Shape + @"after {\deleted gone} noted{\*\atnid A}{\*\atnauthor Ann}\chatn{\*\annotation Remark\par}\par}");
        Assert.Equal("Ann", Assert.Single(document.Notes).Author);

        string markdown = document.ToMarkdown().ToMarkdown();
        foreach (string word in new[] { "Before Boxword after", "~~gone~~", "[^comment1]:", "Ann:", "Remark" }) Assert.Contains(word, markdown);

        OfficeConversionReport? report = null;
        string html = document.ToHtml(new RtfHtmlExportOptions { OnReport = value => report = value }).ToString();
        Assert.DoesNotContain("Headerword", html);
        Assert.Contains(report!.Diagnostics, diagnostic => diagnostic.Message.Contains("headers and footers", StringComparison.Ordinal));
    }
}
