using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfKeepWithNextEmptyParagraphTests {
    [Fact]
    public void EmptyParagraphInAKeepWithNextChainMeasuresAsZeroHeight() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica })
            .Paragraph(paragraph => paragraph.AddText("Lead"), style: new PdfParagraphStyle { KeepWithNext = true })
            .Paragraph(_ => { }, style: new PdfParagraphStyle {
                KeepWithNext = true,
                SpacingBefore = global::OfficeIMO.OfficeLength.Zero,
                SpacingAfter = global::OfficeIMO.OfficeLength.Zero
            })
            .Paragraph(paragraph => paragraph.AddText("Tail"))
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Lead", text);
        Assert.Contains("Tail", text);
    }
}
