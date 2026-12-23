using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlPdf_UsesAnInstalledFontThatCanFormDevanagariSyllables() {
        // Only these installed families have the layout tables; elsewhere the reported loss is correct.
        if (!new[] { "Nirmala UI", "Devanagari Sangam MN", "Noto Sans Devanagari", "Lohit Devanagari" }.Any(family =>
                new OfficeFontFaceCollection().TryAddInstalledFamily(family, OfficeFontFaceDescriptor.Regular, 64 * 1024 * 1024,
                    CancellationToken.None, out _, out _, 64 * 1024 * 1024))) return;
        const string logical = "हिन्दी पुस्तक";

        // The default options throw when text loses its shaping.
        byte[] pdf = HtmlConversionDocument.Parse("<p style='font-family:sans-serif'>" + logical + "</p>").ToPdf().ToBytes();

        Assert.Equal(logical, OfficeIMO.Pdf.PdfReadDocument.Open(pdf).ExtractText().Trim());
    }
}
