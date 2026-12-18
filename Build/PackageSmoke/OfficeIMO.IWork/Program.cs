using System.Security.Cryptography;
using OfficeIMO;
using OfficeIMO.IWork;
using OfficeIMO.Reader;
using OfficeIMO.Reader.IWork;
using OfficeIMO.Workflows;
using OfficeIMO.Workflows.IWork;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddIWorkHandler().Build();
OfficeWorkflowRunner runner = IWorkWorkflow.CreateRunner(conversionOptions: new IWorkConversionOptions {
    Mode = IWorkConversionMode.EditableOnly,
    NormalizeWorksheetNames = true
});
string outputRoot = Path.Combine(Path.GetTempPath(), "officeimo-iwork-package-smoke-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(outputRoot);
try {
    var created = IWorkKeynoteDocument.Create();
    created.AddSlide(OfficeColor.Parse("E6F2FF")).AddText("Zażółć gęślą jaźń\nA😀B — café",
        OfficeLength.Points(60), OfficeLength.Points(100), OfficeLength.Points(840), OfficeLength.Points(260),
        fontFamily: "Arial", fontSize: OfficeLength.Points(40), color: OfficeColor.Parse("003366"));
    created.AddSlide();
    string createdPath = Path.Combine(outputRoot, "created.key");
    created.Save(createdPath);
    if (!created.ToBytes().SequenceEqual(File.ReadAllBytes(createdPath)))
        throw new InvalidOperationException("Packed native creation is not deterministic.");
    var createdSource = IWorkDocument.Load(createdPath).ReadKeynote();
    if (!createdSource.HasEditableContent || createdSource.Slides.Count != 2
        || createdSource.Slides[0].TextBoxes[0].Content.Paragraphs[0].Runs[0].Style.Color?.ToRgbHex() != "003366")
        throw new InvalidOperationException("Packed native Keynote creation lost its text or styles.");
    OfficeWorkflowResult createdResult = await runner.RunAsync(new OfficeWorkflowRequest {
        InputPath = createdPath, OutputPath = Path.Combine(outputRoot, "created.pptx"),
        Operation = OfficeWorkflowOperation.Convert, ConversionRouteId = "keynote-pptx"
    });
    if (!createdResult.Succeeded || !createdResult.Diagnostics.Any(d => d.Code == global::OfficeIMO.OfficeDiagnosticCodes.ConversionOutputReopened))
        throw new InvalidOperationException("Packed created Keynote conversion failed: " + createdResult.Summary);
    foreach ((string extension, string route, string target, string text) in new[] {
        ("pages", "pages-docx", "docx", "hello pages"),
        ("numbers", "numbers-xlsx", "xlsx", "Z"),
        ("key", "keynote-pptx", "pptx", "hello keynote")
    }) {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "simple." + extension);
        byte[] payload = File.ReadAllBytes(path);
        string hash = Convert.ToHexString(SHA256.HashData(payload)).ToLowerInvariant();
        OfficeDocumentReadResult read = await reader.ReadDocumentAsync(path);
        if (read.Kind != ReaderInputKind.IWork || read.Source.SourceHash != hash
            || read.Source.Length != payload.LongLength
            || read.Chunks.Any(chunk => chunk.SourceHash != hash || chunk.SourceLength != payload.LongLength)
            || !read.Chunks.Any(chunk => chunk.Text.Contains(text, StringComparison.Ordinal))) {
            throw new InvalidOperationException("Packed Reader ingestion failed for " + extension + ".");
        }
        if (extension == "key") {
            IWorkKeynoteProjection source = IWorkDocument.Load(path).ReadKeynote();
            IWorkTextBox body = source.Slides[0].TextBoxes.Single(box =>
                box.Content.PlainText.Contains("first bullet", StringComparison.Ordinal));
            IWorkTextBoxLayout? frame = body.Layout;
            IWorkListLayout? list = body.Content.Paragraphs[0].ListLayout;
            if (body.Geometry is not { } geometry || geometry.Width.ToPoints() <= 0 || geometry.Height.ToPoints() <= 0
                || frame is not { ShrinkToFit: true } || frame.LeftInset?.ToPoints() != 4 || frame.TopInset?.ToPoints() != 4
                || frame.RightInset?.ToPoints() != 4 || frame.BottomInset?.ToPoints() != 4
                || list is null || list.TextIndentEm != 1 || list.MarkerIndent.ToPoints() != 0
                || Math.Abs(list.MarkerScale - 1.23) > 0.000001) {
                throw new InvalidOperationException("Packed Keynote source APIs lost frame or list layout.");
            }
        }
        string output = Path.Combine(outputRoot, "converted." + target);
        var request = new OfficeWorkflowRequest {
            InputPath = path, OutputPath = output, Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = route
        };
        OfficeWorkflowResult result = await runner.RunAsync(request);
        if (!result.Succeeded || !File.Exists(output)
            || !result.Diagnostics.Any(diagnostic => diagnostic.Code == global::OfficeIMO.OfficeDiagnosticCodes.ConversionOutputReopened)
            || result.ConversionEvidence?.Facts["projectionKind"] != "EditableReconstruction"
            || result.ConversionEvidence.Facts["partialEditableReconstruction"] != "False"
            || result.ConversionEvidence.Facts["omittedSourceUnitCount"] != "0"
            || result.ConversionEvidence.Facts["unassessedSourceUnitCount"] != "0") {
            throw new InvalidOperationException("Packed conversion failed for " + route + ": " + result.Summary);
        }
        if (extension == "numbers") {
            if (!result.ConversionEvidence.Diagnostics.Any(diagnostic => diagnostic.Code == "IWORK_NUMBERS_CELL_PADDING_APPROXIMATED"
                    && diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.Approximation))
                throw new InvalidOperationException("Packed Numbers conversion did not report its standard padding approximation.");
        }
        switch (extension) {
            case "pages":
                using (var document = OfficeIMO.Word.WordDocument.Load(output)) {
                    if (!document.Paragraphs.Any(paragraph => paragraph.Text == "hello pages"))
                        throw new InvalidOperationException("Packed Pages conversion lost its body text.");
                }
                break;
            case "numbers":
                using (var workbook = OfficeIMO.Excel.ExcelDocument.Load(output)) {
                    if (workbook.Sheets.Count != 1 || workbook.Sheets[0].Cell(1, 1).GetValue<string>() != "a"
                        || workbook.Sheets[0].Cell(2, 2).GetValue<double>() != 2d
                        || workbook.Sheets[0].Cell(3, 3).GetValue<string>() != "Z")
                        throw new InvalidOperationException("Packed Numbers conversion lost its typed grid values.");
                }
                break;
            case "key":
                using (var presentation = OfficeIMO.PowerPoint.PowerPointDocument.Load(output)) {
                    if (presentation.Slides.Count != 2
                        || !presentation.Slides[0].TextBoxes.Any(box => box.Text.Contains("hello keynote", StringComparison.Ordinal))
                        || !presentation.Slides[1].TextBoxes.Any(box => box.Text.Contains("second slide", StringComparison.Ordinal)))
                        throw new InvalidOperationException("Packed Keynote conversion lost slide content or order.");
                }
                break;
        }
    }
} finally {
    Directory.Delete(outputRoot, recursive: true);
}
Console.WriteLine("OfficeIMO iWork Reader and conversion package smoke passed on "
    + System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription + ".");
