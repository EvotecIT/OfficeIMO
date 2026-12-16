using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class DrawLossEvidenceCommandTests {
    [Fact]
    public async Task StrictDrawConversionRetainsLaterPageAndPdfSaveFailureDiagnostics() {
        string root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-draw-loss-evidence-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            string input = Path.Combine(root, "source.fodg"), destination = Path.Combine(root, "result.pdf");
            var drawing = OdgDocument.Create();
            drawing.Properties.Title = "Unprojected source metadata";
            drawing.AddPage("First").Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(12), OfficeLength.Centimeters(5)), string.Empty)
                .AddParagraph("native capitalization").TextCase = OfficeTextCase.Capitalize;
            drawing.AddPage("Second").Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(12), OfficeLength.Centimeters(5)), char.ConvertFromUtf32(0x10FFFF));
            drawing.Save(input, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
            byte[] originalSource = File.ReadAllBytes(input), original = { 1, 2, 3 };
            File.WriteAllBytes(destination, original);
            using var output = new MemoryStream();
            using var error = new StringWriter();
            int result = await OfficeImoToolApp.RunAsync(["convert", input, destination, "--force", "--require-no-loss"], Stream.Null, output, error);
            Assert.NotEqual((int)OfficeImoToolExitCode.Success, result);
            Assert.Contains("page:1:First", error.ToString(), StringComparison.Ordinal);
            Assert.Contains("page:2:Second", error.ToString(), StringComparison.Ordinal);
            string diagnostics = error.ToString();
            Assert.Contains("text-glyph-replaced", diagnostics, StringComparison.Ordinal);
            Assert.Contains("U+10FFFF", diagnostics, StringComparison.Ordinal);
            Assert.Empty(output.ToArray());
            Assert.Equal(original, File.ReadAllBytes(destination));
            Assert.Equal(originalSource, File.ReadAllBytes(input));

            error.GetStringBuilder().Clear();
            Assert.Equal((int)OfficeImoToolExitCode.Success, await OfficeImoToolApp.RunAsync(["convert", input, destination, "--force"], Stream.Null, output, error));
            string printed = error + System.Text.Encoding.UTF8.GetString(output.ToArray());
            Assert.Contains("U+10FFFF", printed, StringComparison.Ordinal);
            Assert.NotEqual(original, File.ReadAllBytes(destination));
        } finally { Directory.Delete(root, true); }
    }
}
