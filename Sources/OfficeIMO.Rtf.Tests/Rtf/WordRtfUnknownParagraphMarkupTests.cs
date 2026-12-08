using DocumentFormat.OpenXml;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

/// <summary>
/// Word markup inside a wrapper the package doesn't know (a vendor element) is held untyped and isn't part of the
/// document model: RTF export and its report read every story as if the wrapper weren't there. Word run markup the
/// package holds untyped beside a paragraph's runs is skipped the same way.
/// </summary>
public sealed class WordRtfUnknownParagraphMarkupTests {
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string VendorNamespace = "urn:officeimo:tests:vendor";

    // A framed paragraph, a footnote reference, a comment anchor and a run outside any paragraph, all inside the wrapper.
    private const string WrappedMarkup =
        "<w:p><w:pPr><w:framePr w:w=\"2000\" w:h=\"400\"/></w:pPr><w:r><w:t>Wrapped</w:t></w:r></w:p>" +
        "<w:r><w:footnoteReference w:id=\"1\"/></w:r>" +
        "<w:commentRangeStart w:id=\"7\"/><w:r><w:commentReference w:id=\"7\"/></w:r>";

    [Theory]
    [InlineData("body")]
    [InlineData("run")]
    [InlineData("table cell")]
    [InlineData("header")]
    [InlineData("footnote")]
    [InlineData("text box")]
    public void MarkupInsideAnUnknownWrapperDoesNotChangeTheExport(string story) {
        (string expectedRtf, string expectedReport) = Export(wrappedStory: null);

        (string actualRtf, string actualReport) = Export(story);

        Assert.Equal(expectedRtf, actualRtf);
        Assert.Equal(expectedReport, actualReport);
        Assert.DoesNotContain("Wrapped", actualRtf, StringComparison.Ordinal);
    }

    [Fact]
    public void AnXmlCommentKeepsAnImageInsideItsParagraph() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        using (var stream = new MemoryStream(OnePixelPng(), writable: false)) {
            paragraph.AddImage(stream, "inline.png", OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16),
                options: new WordImageOptions { AltText = "Inline image" });
        }
        Assert.IsType<RtfImage>(Assert.Single(document.ToRtf().Blocks));

        paragraph.Edit(sdkParagraph => sdkParagraph.AppendChild(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!--note-->")));

        RtfParagraph converted = Assert.IsType<RtfParagraph>(Assert.Single(document.ToRtf().Blocks));
        Assert.Equal("Inline image", Assert.IsType<RtfImage>(Assert.Single(converted.Inlines)).Description);
    }

    private static byte[] OnePixelPng() => Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=");

    private static (string Rtf, string Report) Export(string? wrappedStory) {
        using var document = WordDocument.Create();
        WordParagraph header = document.PageSetup.Header.AddParagraph("Header text");
        WordParagraph body = document.AddParagraph("Body text");
        WordFootNote note = body.AddFootNote("Note text");
        WordTable table = document.AddTable(1, 1);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Cell text";
        WordTextBox box = document.AddTextBox("Box text");

        switch (wrappedStory) {
            case "body": body.Edit(paragraph => paragraph.AppendChild(Wrapper())); break;
            case "run": body.Edit(paragraph => paragraph.Elements<DocumentFormat.OpenXml.Wordprocessing.Run>().First().AppendChild(Wrapper())); break;
            case "table cell": table.Rows[0].Cells[0].Edit(cell => cell.AppendChild(Wrapper())); break;
            case "header": header.Edit(paragraph => paragraph.AppendChild(Wrapper())); break;
            case "footnote": note.Paragraphs!.Last().Edit(paragraph => paragraph.AppendChild(Wrapper())); break;
            case "text box": box.Paragraphs.Last().Edit(paragraph => paragraph.AppendChild(Wrapper())); break;
        }

        RtfDocument rtf = document.ToRtf(null, out OfficeConversionReport report);
        string diagnostics = string.Join("\n", report.Diagnostics.Select(diagnostic =>
            diagnostic.Code + " " + diagnostic.Message));
        return (rtf.ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value, diagnostics);
    }

    // Built as unknown markup with inner XML, the way the package holds it when loaded: the Word elements inside stay untyped.
    private static OpenXmlUnknownElement Wrapper() {
        var wrapper = new OpenXmlUnknownElement("x", "wrapper", VendorNamespace);
        wrapper.InnerXml = $"<x:group xmlns:x=\"{VendorNamespace}\" xmlns:w=\"{WordNamespace}\">{WrappedMarkup}</x:group>";
        return wrapper;
    }
}
