using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A straight line that stands in a header's text like a character is drawn on its own line of the header, and the
    // header keeps its layout.
    [Fact]
    public void SaveAsPdf_InlineLineInAHeaderKeepsTheHeaderLayout() {
        using WordDocument document = WordDocument.Create();
        document.PageSetup.Header.AddParagraph("HEADING").Edit(p => {
            p.ParagraphProperties = new W.ParagraphProperties(new W.SpacingBetweenLines { Before = "1200", After = "600" });
            W.Drawing drawing = RunningGroupDrawing(0, 0, 468, 0, "", "<wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"@W\" cy=\"0\"/></a:xfrm>" +
                "<a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom><a:ln w=\"25400\"><a:solidFill><a:srgbClr val=\"00BFB3\"/></a:solidFill></a:ln></wps:spPr><wps:bodyPr/></wps:wsp>", group: false);
            string anchor = drawing.OuterXml;
            string content = anchor.Substring(anchor.IndexOf("<wp:extent", StringComparison.Ordinal));
            p.Append(new W.Run(new W.Drawing("<w:drawing " + RunningGroupNamespaces + "><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">" + content.Replace("</wp:anchor>", "</wp:inline>"))));
        });
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
        Assert.InRange(words["HEADING"], 792D - 36D - 80D, 792D - 36D - 60D);
        var line = Assert.Single(page.Paths, path => path.IsStroked).GetBoundingRectangle()!.Value;
        Assert.InRange(line.Width, 467D, 471D);
        Assert.InRange(line.Bottom, words["BODY"], words["HEADING"]);
        Assert.True(words["HEADING"] - words["BODY"] > 30D);
    }
}
