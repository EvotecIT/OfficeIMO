using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using A = DocumentFormat.OpenXml.Drawing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointPdfFontResetTests {
    [Theory]
    [InlineData("run")]
    [InlineData("textbox")]
    [InlineData("cell")]
    public void Explicit_regular_font_overrides_inherited_bold_and_italic_after_save(string surface) {
        using var saved = new MemoryStream();
        using (var presentation = PowerPointDocument.Create()) {
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(180));
            var slide = presentation.AddSlide();
            PowerPointParagraph paragraph;
            if (surface == "cell") {
                var table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(34), Width = global::OfficeIMO.OfficeLength.Points(160), Height = global::OfficeIMO.OfficeLength.Points(80) });
                table.ApplyStyle(PowerPointTableStylePreset.Plain);
                var cell = table.GetCell(0, 0);
                cell.Text = "Plain"; cell.FontFamily = "Helvetica"; cell.FontSize = global::OfficeIMO.OfficeLength.Points(18);
                paragraph = cell.Paragraphs[0];
                paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties(new A.DefaultRunProperties { Bold = true, Italic = true }));
                cell.Bold = false; cell.Italic = false;
            } else {
                var box = slide.AddTextBox("Plain",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(34),global::OfficeIMO.OfficeLength.Points(160),global::OfficeIMO.OfficeLength.Points(80));
                box.FontFamily = "Helvetica"; box.FontSize = global::OfficeIMO.OfficeLength.Points(18);
                paragraph = box.Paragraphs[0];
                paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties(new A.DefaultRunProperties { Bold = true, Italic = true }));
                if (surface == "run") { paragraph.Runs[0].Bold = false; paragraph.Runs[0].Italic = false; }
                else { box.Bold = false; box.Italic = false; }
            }
            presentation.Save(saved);
        }
        saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        Assert.Empty(reopened.ValidateWithSchema());
        var actual = surface == "cell" ? reopened.Slides[0].Tables.Single().GetCell(0, 0).Paragraphs[0]
            : reopened.Slides[0].TextBoxes.Single().Paragraphs[0];
        var properties = Assert.Single(actual.ReadFixtureParagraph().Elements<A.Run>()).RunProperties!;
        Assert.NotNull(properties.Bold); Assert.False(properties.Bold.Value);
        Assert.NotNull(properties.Italic); Assert.False(properties.Italic.Value);
        using var pdf = PdfPigDocument.Open(reopened.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal("Plain", string.Concat(letters.Select(letter => letter.Value)));
        Assert.All(letters, letter => {
            Assert.DoesNotContain("Bold", letter.FontName, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Oblique", letter.FontName, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Italic", letter.FontName, StringComparison.OrdinalIgnoreCase);
        });
    }
}
