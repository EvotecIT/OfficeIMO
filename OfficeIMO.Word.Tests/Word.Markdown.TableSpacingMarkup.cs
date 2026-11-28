using System.Xml;
using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>
/// The gap Markdown import adds after a body table goes to the paragraph that directly follows it in the live main
/// document, counting XML comments as content between them, with the paragraph properties placed first.
/// </summary>
public sealed class WordMarkdownTableSpacingMarkupTests {
    [Fact]
    public void AnXmlCommentBetweenATableAndAParagraphKeepsTheParagraphFlush() {
        W.Paragraph after = null!;
        using WordDocument document = Convert((_, body) => {
            body.AppendChild(Table());
            body.AppendChild(new OpenXmlMiscNode(XmlNodeType.Comment, "<!--note-->"));
            after = body.AppendChild(new W.Paragraph(new W.Run(new W.Text("After"))));
        });

        Assert.Null(after.ParagraphProperties?.SpacingBetweenLines?.Before);
    }

    [Fact]
    public void TheGapGoesFirstInAParagraphThatStartsWithAnXmlComment() {
        W.Paragraph after = null!;
        using WordDocument document = Convert((_, body) => {
            body.AppendChild(Table());
            after = body.AppendChild(new W.Paragraph(
                new OpenXmlMiscNode(XmlNodeType.Comment, "<!--note-->"), new W.Run(new W.Text("After"))));
        });

        Assert.IsType<W.ParagraphProperties>(after.FirstChild);
        Assert.Equal("200", after.ParagraphProperties!.SpacingBetweenLines!.Before!.Value);
    }

    [Fact]
    public void TheGapGoesToTheLiveMainDocument() {
        using WordDocument document = Convert((target, body) => {
            body.AppendChild(Table());
            body.AppendChild(new W.Paragraph(new W.Run(new W.Text("After"))));
            var main = body.Ancestors<W.Document>().Single();
            var part = target._wordprocessingDocument!.MainDocumentPart!;
            part.Document = (W.Document)main.CloneNode(true);
        });

        W.Paragraph after = document._wordprocessingDocument!.MainDocumentPart!.Document!.Body!
            .Elements<W.Paragraph>().Single(paragraph => paragraph.InnerText == "After");
        Assert.Equal("200", after.ParagraphProperties?.SpacingBetweenLines?.Before?.Value);
    }

    private static WordDocument Convert(Action<WordDocument, W.Body> render) {
        var options = new MarkdownWordExportOptions {
            RawHtmlRenderer = (_, document, _) => {
                render(document, document._wordprocessingDocument!.MainDocumentPart!.Document!.Body!);
                return true;
            }
        };
        return OfficeIMO.Markdown.MarkdownDocument.Parse("<div>raw</div>\n").ToWord(options);
    }

    private static W.Table Table() => new(new W.TableRow(new W.TableCell(new W.Paragraph(new W.Run(new W.Text("Cell"))))));
}
