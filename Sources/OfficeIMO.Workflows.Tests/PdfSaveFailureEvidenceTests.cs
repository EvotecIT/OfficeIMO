using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows.Tests;

public sealed class PdfSaveFailureEvidenceTests {
    [Theory]
    [InlineData(".fodg", "odg-pdf")]
    [InlineData(".docx", "docx-pdf")]
    [InlineData(".xlsx", "xlsx-pdf")]
    [InlineData(".pptx", "pptx-pdf")]
    public async Task PdfEncodingFailureRetainsStructuredEvidenceAndPreservesFiles(string extension, string route) {
        string root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-pdf-failure-evidence-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            string input = Path.Combine(root, "source" + extension), output = Path.Combine(root, "result.pdf");
            const string text = "مرحبا";
            if (extension == ".docx") { using var word = WordDocument.Create(input); word.AddParagraph(text); word.Save(); }
            else if (extension == ".xlsx") { using var excel = ExcelDocument.Create(input); excel.AddSheet("Unicode").Cell(1, 1).Value(text); excel.Save(); }
            else if (extension == ".pptx") { using var ppt = PowerPointDocument.Create(input); ppt.AddSlide().AddTextBox(text); ppt.Save(); }
            else {
                var drawing = OdgDocument.Create();
                drawing.AddPage("Unicode").Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(12), OfficeLength.Centimeters(5)), text);
                drawing.Save(input, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
            }
            byte[] source = File.ReadAllBytes(input), destination = { 1, 2, 3 };
            File.WriteAllBytes(output, destination);
            // Portable hosts can deliberately disable font discovery and generated fallbacks.
            var options = new OfficeConversionOptions();
            if (extension == ".docx") options.WordPdf = new() { PdfOptions = { TextFallbacks = PdfTextFallbackFeatures.None, ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() } };
            else if (extension == ".xlsx") options.ExcelPdf = new() { PdfOptions = { TextFallbacks = PdfTextFallbackFeatures.None, ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() } };
            else if (extension == ".pptx") options.PowerPointPdf = new() { PdfOptions = { TextFallbacks = PdfTextFallbackFeatures.None, ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() } };
            else options.RouteOptions = new OfficeWorkflowRouteOptions {
                Draw = new() { PdfOptions = new() { EmbedDefaultFonts = false, TextFallbacks = PdfTextFallbackFeatures.None } }
            };
            var result = await new OfficeWorkflowRunner().RunAsync(new() {
                Operation = OfficeWorkflowOperation.Convert, InputPath = input, OutputPath = output,
                ConversionRouteId = route, FileConflict = OfficeFileConflictPolicy.Replace,
                ConversionOptions = options
            });
            Assert.False(result.Succeeded);
            var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
            const string encodingCode = "unsupported-text-glyph";
            Assert.Contains(evidence.Diagnostics, finding => finding.Code == encodingCode);
            Assert.Contains(result.Diagnostics, finding => finding.Code == encodingCode);
            Assert.Equal(source, File.ReadAllBytes(input));
            Assert.Equal(destination, File.ReadAllBytes(output));
            Assert.Empty(Directory.GetFiles(root, ".*.tmp"));
        } finally { Directory.Delete(root, true); }
    }
}
