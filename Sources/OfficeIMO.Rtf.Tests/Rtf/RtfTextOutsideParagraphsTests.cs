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
    [InlineData(@"{\shpgrp{\*\shpinst\shpleft0}" + Shape + "}", "Boxword")]
    [InlineData(@"{\*\moMath\uc0{\mr \u945x}}", "αx")]
    [InlineData(@"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 136}}{\sp{\sn gtextUNICODE}{\sv Artword}}}}", "Artword")]
    [InlineData(@"{\b\shp{\*\shpinst{\sp{\sn shapeType}{\sv 136}}{\sp{\sn gtextUNICODE}{\sv Artword}}}}", "Artword")]
    [InlineData(@"{\mmath{\*\moMathPara{\*\moMath{\mr x=}{\mf{\mfPr{\mtype bar}}{\mnum{\mr a+b}}{\mden{\mr 2}}}}}{\mmathPict picture}}", "x=(a+b)/2")]
    [InlineData(@"{\*\moMath{\msSup{\me{\mr x}}{\msup{\mr 2}}}{\mrad{\mdeg}{\me{\mr y}}}{\mnary{\mnaryPr{\mchr \u8721?}}{\msub{\mr i}}{\msup{\mr n}}{\me{\mr z}}}}", "x^2√y∑_i^n z")]
    [InlineData(@"{\field{\*\fldinst EQ \\f(a,b+1)\\r(3,x)\\b\\bc\\[(\\s\\up8(c))}{\fldrslt }}", "a/(b+1)3√x[c]")]
    [InlineData(@"{\field{\*\fldinst EQ \\* jc2 \\* ""Font:Arial"" \\* hps10 \\o\\ad(\\s\\up 9(ruby),base)}{\fldrslt }}", "base(ruby)")]
    [InlineData(@"{\field{\*\fldinst FORMDROPDOWN {\*\formfield{\fftype2\ffres25\ffdefres1{\*\ffl One}{\*\ffl Two}}}}{\fldrslt }}", "Two")]
    [InlineData(@"{\field{\*\fldinst EQ \\f(a,b)}{\fldrslt Shown}}", "Shown")]
    [InlineData(@"{\field{\*\fldinst SHAPE}{\fldrslt {" + Shape + "}}}", "Boxword")]
    [InlineData(@"{\b\shp{\*\shpinst\shpleft0{\sp{\sn shapeType}{\sv 202}}{\shptxt\pard Boxword\par}}}", "Boxword")]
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
    public void FormattingAddedToWordArtTextIsSaved() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi A {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 136}}{\sp{\sn gtextUNICODE}{\sv Artword}}}}\par}");
        Assert.DoesNotContain("shptxt", document.ToRtf());

        FindRun(document).Bold = true;
        Assert.True(FindRun(RtfDocument.Parse(document.ToRtf())).Bold);

        static RtfRun FindRun(RtfDocument source) => source.Blocks.OfType<RtfParagraph>().SelectMany(paragraph => paragraph.Inlines).OfType<RtfShape>().Single()
            .TextBoxParagraphs.Single().Inlines.OfType<RtfRun>().Single();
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

    [Theory]
    [InlineData(@"{0}")]
    [InlineData(@"{{\field{{\*\fldinst SHAPE}}{{\fldrslt {0}}}}}")]
    public void APictureThatStartsATextBoxStaysInIt(string around) {
        string shape = @"{\shp{\*\shpinst\shpleft0{\sp{\sn shapeType}{\sv 202}}{\shptxt\pard{\pict\pngblip 0102}Boxword\par}}}";
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi A " + string.Format(around, shape) + @"\par}");

        Assert.Empty(document.Blocks.OfType<RtfImage>());
        Assert.Single(document.Blocks);
        Assert.Contains(@"\pngblip", document.ToRtf());
    }

    [Fact]
    public void AnOldTextBoxKeepsThePlaceWrittenBeforeOrAfterItsText() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi A {\*\do\dptxbx\dpx10\dpy20\dpxsize300\dpysize90{\dptxbxtext\pard One\par}\dptxbx{\dptxbxtext\pard Two\par}\dpx40\dpy50\dpxsize60\dpysize70\dprect\dpx1\dpy2\dpxsize3\dpysize4}\par}");
        string rtf = document.ToRtf();
        Assert.Contains(@"\shpleft10\shptop20\shpright310\shpbottom110", rtf);
        Assert.Contains(@"\shpleft40\shptop50\shpright100\shpbottom120", rtf);
    }

    [Fact]
    public void ACommentInsideAFootnoteReachesMarkdown() {
        RtfDocument document = RtfDocument.Create();
        var comment = new RtfNote(RtfNoteKind.Annotation);
        comment.AddParagraph("Remark");
        document.AddNote(RtfNoteKind.Footnote).AddParagraph().AddText("Footnote").Note = comment;

        string markdown = document.ToMarkdown().ToMarkdown();
        foreach (string word in new[] { "[^fn1]:", "Footnote", "[^comment1]:", "Remark" }) Assert.Contains(word, markdown);
    }

    [Fact]
    public void MarkdownKeepsShapesAndCommentsAndHtmlReportsHeaders() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\header Headerword\par}Before" + Shape + @"after {\deleted gone} noted{\*\atnid A}{\*\atnauthor <b>Ann}\chatn{\*\annotation Remark\par}\par}");
        Assert.Equal("<b>Ann", Assert.Single(document.Notes).Author);

        string markdown = document.ToMarkdown().ToMarkdown();
        foreach (string word in new[] { "Before Boxword after", "~~gone~~", "[^comment1]:", "Ann:", "Remark" }) Assert.Contains(word, markdown);
        // The name is text, never markup.
        Assert.DoesNotContain("<b>", markdown);

        foreach (OfficeHtmlShell shell in new[] { OfficeHtmlShell.Document, OfficeHtmlShell.Fragment }) {
            OfficeConversionReport? report = null;
            var options = new RtfHtmlExportOptions { OnReport = value => report = value };
            options.DocumentOutput.Shell = shell;
            Assert.DoesNotContain("Headerword", document.ToHtml(options).ToString());
            Assert.Contains(report!.Diagnostics, diagnostic => diagnostic.Message.Contains("headers and footers", StringComparison.Ordinal));
        }
    }
}
