using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_KeepsTextOfADocumentWithThousandsOfInheritedStyles() {
        const int count = 4_500;
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => {
            for (int index = 0; index < count; index++) {
                var style = new Style(new StyleName { Val = "Imported " + index }) { Type = StyleValues.Paragraph, StyleId = "Imported" + index, CustomStyle = true };
                if (index % 4 != 0) style.Append(new BasedOn { Val = "Imported" + (index - 1) });
                styles.Append(style);
            }
        });
        for (int index = 0; index < count; index++) document.AddParagraph("P" + index).SetStyleId("Imported" + index);

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());

        Assert.Contains("P4499", pdf.GetPage(pdf.NumberOfPages).Text);
    }

    [Fact]
    public void SaveAsPdf_RefusesAnEndlessStyleChain() {
        using WordDocument document = WordDocument.Create();
        // Set before the styles exist, because setting a style looks through all it is based on.
        document.AddParagraph("Text").SetStyleId("Deep0");
        WordPartXml.EditStyles(document, styles => {
            for (int index = 0; index < 20_000; index++)
                styles.Append(new Style(new StyleName { Val = "Deep " + index }, new BasedOn { Val = "Deep" + (index + 1) }) {
                    Type = StyleValues.Paragraph, StyleId = "Deep" + index, CustomStyle = true
                });
        });

        Assert.Throws<InvalidDataException>(() => document.ToPdf().ToBytes());
    }
}
