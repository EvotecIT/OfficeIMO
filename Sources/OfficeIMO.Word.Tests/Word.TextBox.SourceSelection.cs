using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("drawing", "body")]
    [InlineData("vml", "body")]
    [InlineData("mixed", "body")]
    [InlineData("drawing", "header")]
    [InlineData("vml", "header")]
    [InlineData("mixed", "header")]
    [InlineData("drawing", "footer")]
    [InlineData("vml", "footer")]
    [InlineData("mixed", "footer")]
    public void TextBoxWrappersSelectTheirOwnSourceInSharedRun(string kind, string story) {
        using WordDocument document = WordDocument.Create();
        WordParagraph host = story == "header" ? document.PageSetup.Header.AddParagraph("Host")
            : story == "footer" ? document.PageSetup.Footer.AddParagraph("Host") : document.AddParagraph("Host");
        WordTextBox first = kind == "vml" ? host.AddTextBox("First", new WordTextBoxOptions { Vml = true }) : host.AddTextBox("First", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        WordTextBox second = kind == "drawing" ? host.AddTextBox("Second", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }) : host.AddTextBox("Second", new WordTextBoxOptions { Vml = true });
        Assert.Equal("First", first.Paragraphs.Single().Text.TrimEnd('\n'));
        Assert.Equal("Second", second.Paragraphs.Single().Text.TrimEnd('\n'));
        first.Paragraphs.Single().Text = "First edited";
        second.Paragraphs.Single().Text = "Second edited";
        first.AltText = "First description";
        second.AltText = "Second description";
        Assert.Equal("First edited", first.Paragraphs.Single().Text.TrimEnd('\n'));
        Assert.Equal("Second edited", second.Paragraphs.Single().Text.TrimEnd('\n'));
        var parent = Assert.IsType<WordTextBox>(second.Paragraphs.Single().Parent);
        Assert.Equal("Second edited", parent.Paragraphs.Single().Text.TrimEnd('\n'));
        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        var boxes = story == "header" ? reopened.PageSetup.Header.TextBoxes
            : story == "footer" ? reopened.PageSetup.Footer.TextBoxes : reopened.TextBoxes;
        Assert.Equal(new[] { "First edited", "Second edited" }, boxes.Select(box => box.Paragraphs.Single().Text.TrimEnd('\n')).ToArray());
        Assert.Equal(new[] { "First description", "Second description" }, boxes.Select(box => box.AltText).ToArray());
        Assert.Empty(reopened.ValidateDocument());
        // Header and footer text is a pagination artifact.
        string pdfText = PdfReadDocument.Open(reopened.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }),
            new PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
        Assert.Contains("First edited", pdfText);
        Assert.Contains("Second edited", pdfText);
    }

    // Older OfficeIMO versions wrote header shapes whose mc:Choice requires "wps" with the prefix declared only on the
    // shape inside it. The shape is still read; a prefix bound to a namespace OfficeIMO doesn't know still falls back.
    [Theory]
    [InlineData("", "ChoiceText")]
    [InlineData(" xmlns:wps=\"urn:example:unknown\"", "FallbackText")]
    public void HeaderTextBoxChoiceRequiringAnUndeclaredWpsPrefixIsRead(string choiceDeclaration, string expected) {
        const string Wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
        string header = "<w:hdr " + SilentOmissionNamespaces + "><w:p><w:r><mc:AlternateContent>" +
            "<mc:Choice Requires=\"wps\"" + choiceDeclaration + "><w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
            "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:posOffset>0</wp:posOffset></wp:positionH>" +
            "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx=\"1828800\" cy=\"457200\"/>" +
            "<wp:wrapSquare wrapText=\"bothSides\"/><wp:docPr id=\"1\" name=\"Text Box 1\"/>" +
            "<a:graphic><a:graphicData uri=\"" + Wps + "\"><wps:wsp xmlns:wps=\"" + Wps + "\"><wps:cNvSpPr txBox=\"1\"/>" +
            "<wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1828800\" cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>" +
            "<wps:txbx><w:txbxContent><w:p><w:r><w:t>ChoiceText</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>" +
            "</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>" +
            "<mc:Fallback><w:pict><v:shape id=\"Text Box 1\" style=\"width:144pt;height:36pt\"><v:textbox><w:txbxContent>" +
            "<w:p><w:r><w:t>FallbackText</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>" +
            "</mc:AlternateContent></w:r></w:p></w:hdr>";

        using WordDocument document = LoadSilentOmissionDocument("<w:p><w:r><w:t>Body</w:t></w:r></w:p>", "", header, null);

        WordTextBox box = Assert.Single(document.Sections[0].Headers.Default!.TextBoxes);
        Assert.Equal(expected, box.Paragraphs.Single().Text.TrimEnd('\n'));
    }
}
