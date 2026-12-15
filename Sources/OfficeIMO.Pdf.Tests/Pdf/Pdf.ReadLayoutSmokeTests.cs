using OfficeIMO.Pdf;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class PdfReadLayoutSmokeTests {
    [Fact]
    public void ColumnAwareExtractionStopsWhenCancelled() {
        var document = PdfReadDocument.Open(PdfDocument.Create().Paragraph(p => p.AddText("Cancelled before layout.")).ToBytes());
        Assert.ThrowsAny<OperationCanceledException>(() => document.ExtractTextWithColumns(new PdfTextLayoutOptions(), new CancellationToken(true)));
    }

    [Fact]
    public void PdfReadDocument_ColumnAndStructuredApis_DoNotThrow() {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pdf");
        try {
            var pdf = PdfDocument.Create()
                .WithInfo(title: "Smoke")
                .H1("Header")
                .Paragraph(p => p.AddText("Line one for extraction."))
                .Paragraph(p => p.AddText("Line two for extraction."));

            pdf.Save(path);

            var doc = PdfReadDocument.Open(path);
            Assert.NotNull(doc);
            Assert.NotEmpty(doc.Pages);

            var text = doc.ExtractTextWithColumns();
            Assert.NotNull(text);

            var structured = doc.ExtractStructured();
            Assert.NotNull(structured.Lines);
            Assert.NotNull(structured.Toc);
            Assert.NotNull(structured.Lists);
            Assert.NotNull(structured.LeaderRows);
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Fact]
    public void PdfReadPage_ExtensionApis_DoNotThrow() {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pdf");
        try {
            var pdf = PdfDocument.Create()
                .Paragraph(p => p.AddText("Page extension api smoke."));
            pdf.Save(path);

            var doc = PdfReadDocument.Open(path);
            Assert.NotEmpty(doc.Pages);

            var page = doc.Pages[0];
            var text = page.ExtractTextWithColumns(new PdfTextLayoutOptions {
                ForceSingleColumn = true
            });
            Assert.NotNull(text);

            var structured = page.ExtractStructured(new PdfTextLayoutOptions());
            Assert.NotNull(structured);
            Assert.NotNull(structured.Lines);
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }


}
