using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // The watermark Word writes into a header paragraph, also as a tracked insertion, is drawn once behind the
    // page and leaves the header's own text and layout alone.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_WatermarkInAHeaderParagraphKeepsTheHeaderLayout(bool inserted) {
        using WordDocument document = WordDocument.Create();
        WordParagraph heading = document.PageSetup.Header.AddParagraph("HEADING");
        heading.Edit(p => {
            p.ParagraphProperties = new W.ParagraphProperties(new W.SpacingBetweenLines { Before = "1200", After = "600" });
            var run = new W.Run(new W.Picture("<w:pict xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\">" +
                "<v:shape id=\"PowerPlusWaterMarkObject1\" o:spid=\"_x0000_s2049\" type=\"#_x0000_t136\" style=\"position:absolute;margin-left:0;margin-top:0;width:400pt;height:100pt;z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\" fillcolor=\"silver\" stroked=\"f\">" +
                "<v:textpath style=\"font-family:&quot;Arial&quot;;font-size:1pt\" string=\"DRAFT\"/></v:shape></w:pict>"));
            if (inserted) p.Append(new W.InsertedRun(run) { Id = "7", Author = "Reviewer" });
            else p.Append(run);
        });
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var words = pdf.GetPage(1).GetWords().ToList();
        double header = Assert.Single(words, word => word.Text == "HEADING").Letters[0].StartBaseLine.Y;
        double body = Assert.Single(words, word => word.Text == "BODY").Letters[0].StartBaseLine.Y;
        // The slanted letters of the watermark are drawn once.
        Assert.Equal("DRAFT", string.Concat(words.Where(word => word.Text is not ("HEADING" or "BODY")).Select(word => word.Text)));
        // The space around the header text is kept, which pushes the body down.
        Assert.InRange(header, 792D - 36D - 75D, 792D - 36D - 60D);
        Assert.True(header - body > 30D, $"The body starts {header - body} points below the header text.");
    }
}
