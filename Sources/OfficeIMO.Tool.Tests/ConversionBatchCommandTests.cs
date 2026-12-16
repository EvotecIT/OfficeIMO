using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;
using System.Text.Json;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class ConversionBatchCommandTests {
    [Fact]
    public async Task BatchCommandExecutesAndResumesTheSharedContract() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-batch-cli-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path.Combine(root, "input"));
        try {
            var request = new OfficeBatchOptions {
                InputDirectory = Path.Combine(root, "input"), OutputDirectory = Path.Combine(root, "output"),
                ResumeFrom = Path.Combine(root, "state", "plan.json")
            };
            File.WriteAllText(Path.Combine(request.InputDirectory, "source.txt"), "Literal <b>content</b>");
            for (int run = 0; run < 2; run++) {
                using var output = new MemoryStream();
                using var error = new StringWriter();
                int code = await OfficeImoToolApp.RunAsync(["workflow", "batch", "--input-directory", request.InputDirectory!, "--output-directory", request.OutputDirectory, "--checkpoint", Path.GetDirectoryName(request.ResumeFrom!)!], Stream.Null, output, error);
                Assert.Equal((int)OfficeImoToolExitCode.Success, code);
                string json = Encoding.UTF8.GetString(output.ToArray());
                Assert.Contains("\"completed\":1", json);
                Assert.Contains("\"reused\":" + run, json);
                Assert.Equal(string.Empty, error.ToString());
            }
            Assert.True(File.Exists(Path.Combine(request.OutputDirectory, "source.pdf")));
        } finally { Directory.Delete(root, true); }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task BatchDiagramAcceptanceDoesNotPreventLiteralTextConversion(bool strictLoss) {
        string root = CreateRoot();
        try {
            string input = Path.Combine(root, "input"), destination = Path.Combine(root, "output");
            CreateDraw(Path.Combine(input, "drawing.fodg"));
            File.WriteAllText(Path.Combine(input, "text.txt"), "Literal mixed batch marker");
            string[] acceptance = strictLoss ? ["--require-no-loss"] : ["--max-xml-characters-in-part", "256"];
            var run = await RunBatch(["--input-directory", input, "--output-directory", destination, .. acceptance]);

            Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, run.Code);
            using JsonDocument result = JsonDocument.Parse(run.Output);
            Assert.Equal(1, result.RootElement.GetProperty("summary").GetProperty("completed").GetInt32());
            Assert.Equal(1, result.RootElement.GetProperty("summary").GetProperty("failed").GetInt32());
            Assert.Contains("Literal mixed batch marker",
                PdfReadDocument.Open(File.ReadAllBytes(Path.Combine(destination, "text.pdf"))).ExtractText(), StringComparison.Ordinal);
            Assert.False(File.Exists(Path.Combine(destination, "drawing.pdf")));
            Assert.Contains("drawing.fodg", run.Error, StringComparison.Ordinal);
        } finally { Directory.Delete(root, true); }
    }

    [Fact]
    public async Task BatchDiagramLayerOptionSelectsScreenContent() {
        string root = CreateRoot();
        try {
            string input = Path.Combine(root, "input"), destination = Path.Combine(root, "output");
            var drawing = OdgDocument.Create();
            var page = drawing.AddPage("Layers", OfficeLength.Points(360), OfficeLength.Points(220));
            page.Layers.Add("Screen", OdgLayerDisplay.Screen);
            page.Layers.Add("Print", OdgLayerDisplay.Printer);
            page.Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(8), OfficeLength.Centimeters(1)), "BatchScreenOnly").Layer = "Screen";
            page.Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(3), OfficeLength.Centimeters(8), OfficeLength.Centimeters(1)), "BatchPrintOnly").Layer = "Print";
            drawing.Save(Path.Combine(input, "layers.fodg"), new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });

            var run = await RunBatch(["--input-directory", input, "--output-directory", destination, "--diagram-layers", "screen", "--diagram-max-pages", "1"]);

            Assert.Equal((int)OfficeImoToolExitCode.Success, run.Code);
            string text = PdfReadDocument.Open(File.ReadAllBytes(Path.Combine(destination, "layers.pdf"))).ExtractText();
            Assert.Contains("BatchScreenOnly", text, StringComparison.Ordinal);
            Assert.DoesNotContain("BatchPrintOnly", text, StringComparison.Ordinal);
        } finally { Directory.Delete(root, true); }
    }

    [Fact]
    public async Task ReusedBatchCheckpointRetainsPageQualifiedLossOnStandardError() {
        string root = CreateRoot();
        try {
            string input = Path.Combine(root, "input"), destination = Path.Combine(root, "output");
            CreateDraw(Path.Combine(input, "drawing.fodg"));
            string[] args = ["--input-directory", input, "--output-directory", destination, "--checkpoint", Path.Combine(root, "state")];
            var first = await RunBatch(args);
            Assert.Equal((int)OfficeImoToolExitCode.Success, first.Code);
            string finding = first.Error.Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries)
                .First(line => line.Contains("[page:1:", StringComparison.Ordinal) && line.Contains("capitalization", StringComparison.Ordinal));
            byte[] original = File.ReadAllBytes(Path.Combine(destination, "drawing.pdf"));

            var reused = await RunBatch(args);

            Assert.Equal((int)OfficeImoToolExitCode.Success, reused.Code);
            using JsonDocument result = JsonDocument.Parse(reused.Output);
            Assert.Equal(1, result.RootElement.GetProperty("summary").GetProperty("reused").GetInt32());
            Assert.Contains(finding, reused.Error, StringComparison.Ordinal);
            Assert.Equal(original, File.ReadAllBytes(Path.Combine(destination, "drawing.pdf")));
        } finally { Directory.Delete(root, true); }
    }

    private static string CreateRoot() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-draw-batch-cli-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path.Combine(root, "input"));
        return root;
    }

    private static void CreateDraw(string path) {
        var drawing = OdgDocument.Create();
        drawing.AddPage("Native capitalization").Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(12), OfficeLength.Centimeters(5)), string.Empty)
            .AddParagraph("native capitalization").TextCase = OfficeTextCase.Capitalize;
        drawing.Save(path, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
    }

    private static async Task<(int Code, string Output, string Error)> RunBatch(string[] args) {
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int code = await OfficeImoToolApp.RunAsync(["workflow", "batch", .. args], Stream.Null, output, error);
        return (code, Encoding.UTF8.GetString(output.ToArray()), error.ToString());
    }
}
