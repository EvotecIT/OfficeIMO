using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using OfficeIMO.TestSupport.OpenXml;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public sealed class RtfWordShapeTests {
    private const string Shape = @"{\shp{\*\shpinst\shpleft1440\shptop720\shpright4320\shpbottom1440\shpbxpage\shpbypage\shpwr3{\sp{\sn shapeType}{\sv 202}}{\sp{\sn fillColor}{\sv 255}}" +
        @"{\shptxt\pard First {\b bold}\par\pard Second\par}}}";

    [Fact]
    public void ATextBoxKeepsItsParagraphsFormattingAndPlace() {
        using WordDocument word = RtfDocument.Parse(@"{\rtf1\ansi Before " + Shape + @"after\par}").ToWord();

        WordTextBox box = Assert.Single(word.TextBoxes);
        Assert.Equal(new[] { "First bold", "Second" }, WordPartXml.Body(word)
            .Descendants<DocumentFormat.OpenXml.Wordprocessing.TextBoxContent>().First().Elements().Select(paragraph => paragraph.InnerText));
        Assert.True(Assert.Single(box.Paragraphs, run => run.Text == "bold").Bold);
        Assert.Equal(144D, box.Width.ToPoints(), 3);
        Assert.Equal(0, box.RelativeWidthPercentage);
        Assert.Equal(0, box.RelativeHeightPercentage);
        Assert.Equal(72D, box.HorizontalPositionOffset!.Value.ToPoints(), 3);
        Assert.Equal(WordVerticalRelativePosition.Page, box.VerticalPositionRelativeFrom);
        Assert.Equal(WordTextWrapping.InFrontOfText, box.WrapText);
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), box.FillColor);
        Assert.Empty(word.ValidateDocument());
    }

    [Theory]
    [InlineData(@"{\*\do\dobxcolumn\dptxbx{\dptxbxtext\pard Words\par}\dpx10\dpy20\dpxsize3000\dpysize900}")]
    [InlineData(@"{\shpgrp{\*\shpinst\shpleft0{\shp{\*\shpinst{\shptxt\pard Words\par}}}}}")]
    [InlineData(@"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 136}}{\sp{\sn gtextUNICODE}{\sv Words}}}}")]
    public void OlderTextBoxesGroupsAndWordArtBecomeTextBoxes(string shape) {
        foreach (string content in new[] { @"A " + shape + @"\par", @"{\header A " + shape + @"\par}B\par", @"\trowd\cellx3000\intbl A " + shape + @"\cell\row" }) {
            using WordDocument word = RtfDocument.Parse(@"{\rtf1\ansi " + content + "}").ToWord();
            IEnumerable<WordTextBox> boxes = word.TextBoxes.Concat(word.Sections[0].PageSetup.Header.TextBoxes)
                .Concat(word.Tables.SelectMany(table => table.Rows).SelectMany(row => row.Cells).SelectMany(cell => cell.Paragraphs)
                    .Where(paragraph => paragraph.IsTextBox).Select(paragraph => paragraph.TextBox!));
            Assert.Contains(boxes, box => box.Paragraphs.Any(run => run.Text == "Words"));
            Assert.Empty(word.ValidateDocument());
        }
    }

    [Fact]
    public void APictureInAHeaderTextBoxIsStoredWithTheHeader() {
        const string png = "89504e470d0a1a0a0000000d4948445200000001000000010804000000b51c0c020000000b4944415478da6364f80f00010501012718e3660000000049454e44ae426082";
        using WordDocument word = RtfDocument.Parse(@"{\rtf1\ansi{\header {\shp{\*\shpinst{\shptxt\pard Logo {\pict\pngblip\picwgoal300\pichgoal300 " + png + @"}\par}}}\par}Body\par}").ToWord();
        using var stream = new MemoryStream();
        word.Save(stream);
        stream.Position = 0;

        using var saved = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(stream, false);
        Assert.Contains(saved.MainDocumentPart!.HeaderParts, header => header.ImageParts.Any());
        Assert.Empty(saved.MainDocumentPart.ImageParts);
        Assert.Empty(word.ValidateDocument());
    }

    [Fact]
    public void NumberedParagraphsInATextBoxKeepTheirMarkers() {
        const string item = @"{\pntext 1.\tab}{\*\pn\pnlvlbody\pndec\pnstart1{\pntxta .}}Step\par";
        using WordDocument word = RtfDocument.Parse(@"{\rtf1\ansi A {\shp{\*\shpinst{\shptxt\pard " + item + @"}}}\par B\chftn{\footnote\pard Note {\shp{\*\shpinst{\shptxt\pard " + item + @"}}}\par}\par}").ToWord();

        WordParagraph step = Assert.Single(word.TextBoxes).Paragraphs.First(run => run.Text == "Step");
        Assert.True(step.IsListItem);
        Assert.Contains("1.", WordPartXml.Endnotes(word)!.InnerText);
        Assert.Empty(word.ValidateDocument());
    }

    [Fact]
    public void AListWithoutCachedMarkersKeepsItsNumbersInANote() {
        const string lists = @"{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0\levelstartat1{\leveltext\'02\'00.;}{\levelnumbers\'01;}}\listid7}}{\*\listoverridetable{\listoverride\listid7\listoverridecount0\ls1}}";
        using WordDocument word = RtfDocument.Parse(@"{\rtf1\ansi" + lists + @" B\chftn{\footnote\pard Note {\shp{\*\shpinst{\shptxt\pard\ls1\ilvl0 Step\par\pard\ls1\ilvl0 Next\par}}}\par}\par}").ToWord();

        string note = WordPartXml.Endnotes(word)!.InnerText;
        Assert.Matches(@"1\.\s*Step", note);
        Assert.Matches(@"2\.\s*Next", note);
    }

    [Fact]
    public void ADrawingWithoutTextAddsNoParagraph() {
        RtfDocument source = RtfDocument.Create();
        source.AddParagraph("Only");
        source.AddShape();

        using WordDocument word = source.ToWord();

        Assert.Equal("Only", Assert.Single(word.Paragraphs).Text);
    }

    [Fact]
    public void AShapeInANoteKeepsItsWordsAsLines() {
        using WordDocument word = RtfDocument.Parse(@"{\rtf1\ansi Body{\super\chftn}{\footnote\pard Note " + Shape + @"\par}\par}").ToWord();

        string note = WordPartXml.Footnotes(word)?.InnerText + WordPartXml.Endnotes(word)?.InnerText;
        foreach (string text in new[] { "Note", "First bold", "Second" }) Assert.Contains(text, note);
        Assert.Empty(word.ValidateDocument());
    }

    [Theory]
    [InlineData(@"{\*\moMath{\mf{\mnum{\mr a}}{\mden{\mr b}}}}", "a/b")]
    [InlineData(@"{\field{\*\fldinst EQ \\f(a,b)}{\fldrslt }}", "a/b")]
    [InlineData(@"{\field{\*\fldinst FORMDROPDOWN {\*\formfield{\fftype2\ffres1{\*\ffl One}{\*\ffl Two}}}}{\fldrslt }}", "Two")]
    public void EquationsAndDropdownsKeepWhatTheyShow(string content, string shown) {
        using WordDocument word = RtfDocument.Parse(@"{\rtf1\ansi A " + content + @"\par}").ToWord();

        Assert.Contains(shown, WordPartXml.Body(word).InnerText);
        // Word shows an empty box for a dropdown field without its form settings.
        Assert.DoesNotContain("FORMDROPDOWN", WordPartXml.Body(word).OuterXml);
        Assert.Empty(word.ValidateDocument());
    }
}
