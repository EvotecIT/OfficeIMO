using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using System.Text;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string TypesetFraction =
        "<m:oMath><m:f><m:num><m:r><m:t>p</m:t></m:r></m:num><m:den><m:r><m:t>q</m:t></m:r></m:den></m:f></m:oMath>";

    [Fact]
    public void SaveAsPdf_SetsAFractionInTheLineAndKeepsItsReadableText() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t xml:space=\"preserve\">Before </w:t></w:r>" + TypesetFraction +
            "<w:r><w:t xml:space=\"preserve\"> after</w:t></w:r></w:p>");
        var options = new WordPdfExportOptions {
            PdfOptions = new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers, CompressContentStreams = false }
        };
        byte[] bytes;
        OfficeConversionReport report;
        using (PdfDocument export = document.ToPdf(options, out report))
            bytes = export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        // Hosts without a mathematical font keep the reported linear text.
        if (report.Diagnostics.Any(item => item.Code == "native-equation-linear-text" && item.Message.Contains("no math font"))) return;
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "native-equation-linear-text");

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters;
        UglyToad.PdfPig.Content.Letter Find(string value) => letters.Single(letter => letter.Value.Normalize(NormalizationForm.FormKC) == value);
        double textBaseline = Find("B").StartBaseLine.Y;
        Assert.True(Find("p").StartBaseLine.Y > textBaseline + 1D, "The numerator stands above the text baseline.");
        Assert.True(Find("q").StartBaseLine.Y < textBaseline - 1D, "The denominator stands below the text baseline.");
        Assert.InRange(Find("p").Location.X, letters.First(letter => letter.Value == "e").Location.X, Find("a").Location.X);
        Assert.Contains("(p)/(q)", PdfDocument.Load(new MemoryStream(bytes)).ExtractText());
        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("/S /Formula", raw);
    }

    [Fact]
    public void SaveAsPdf_ReportsEquationsLeftAsTextWhenNoMathFontMayBeUsed() {
        using WordDocument document = LoadReviewMarkupDocument("<w:p>" + TypesetFraction + "</w:p>");
        var pdfOptions = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { PdfOptions = pdfOptions }, out OfficeConversionReport report);
        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == "native-equation-linear-text");
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
        Assert.Contains("(p)/(q)", export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }) is { } bytes
            ? PdfDocument.Load(new MemoryStream(bytes)).ExtractText() : string.Empty);
    }
}
