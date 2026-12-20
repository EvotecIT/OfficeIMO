using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows.Tests;

public sealed class PdfAssemblyFailureEvidenceTests {
    [Fact]
    public void TaggedStructureRefusalKeepsTheCompositionFailureClassification() {
        using var source = PdfDocument.Load(PdfDocument.Create().Paragraph(p => p.AddText("Tagged")).ToBytes());
        var plan = source.PlanMutation(PdfMutationOperation.MergeDocuments);
        var cause = new InvalidOperationException("Nested structure class arrays");
        var refusal = PdfMutationBlockedException.PolicyConflict(plan, "MergePolicy.TaggedStructure", cause);
        Assert.Equal(OfficeWorkflowFailureKind.OperationFailed, OfficeWorkflowRunner.ClassifyFailure(refusal,
            OfficeWorkflowRunner.WorkflowFailureStage.Operation));
    }

    [Fact]
    public async Task DeniedInspectionRemainsAnOperationFailureWithMergeEvidence() {
        string root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-denied-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            string first = Path.Combine(root, "first.pdf"), second = Path.Combine(root, "second.pdf"), output = Path.Combine(root, "out.pdf");
            using var source = PdfDocument.Load(PdfDocument.Create().Paragraph(p => p.AddText("First")).ToBytes());
            File.WriteAllBytes(first, source.Security.Encrypt(new PdfStandardEncryptionOptions("reader") {
                OwnerPassword = "owner", AllowedPermissions = PdfStandardPermissions.None
            }).Pdf);
            File.Copy(first, second);
            var result = await new OfficeWorkflowRunner().AssemblePdfAsync(new() {
                Sources = [first, second], OutputPath = output, PdfPassword = "reader"
            });
            Assert.Equal(OfficeWorkflowFailureKind.OperationFailed, result.FailureKind);
            var failure = Assert.Single(result.Diagnostics, d => d.Code == "PdfAssemblyFailed");
            Assert.Equal(nameof(PdfMutationBlockedException), failure.Details["exceptionType"]);
            Assert.Equal(nameof(PdfMutationOperation.MergeDocuments), failure.Details["pdfOperation"]);
            Assert.False(File.Exists(output));
        } finally { Directory.Delete(root, true); }
    }

    [Theory]
    [InlineData(".docx", "docx-pdf")]
    [InlineData(".xlsx", "xlsx-pdf")]
    [InlineData(".pptx", "pptx-pdf")]
    [InlineData(".html", "html-pdf")]
    public async Task AssemblyNormalizationRetainsTheSameSaveFailureDiagnosticsAsConversion(string extension, string route) {
        string root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-assembly-failure-evidence-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            string input = Path.Combine(root, "source" + extension), output = Path.Combine(root, "result.pdf");
            const string text = "مرحبا";
            if (extension == ".docx") { using var word = WordDocument.Create(input); word.AddParagraph(text); word.Save(); }
            else if (extension == ".xlsx") { using var excel = ExcelDocument.Create(input); excel.AddSheet("Unicode").Cell(1, 1).Value(text); excel.Save(); }
            else if (extension == ".pptx") { using var ppt = PowerPointDocument.Create(input); ppt.AddSlide().AddTextBox(text); ppt.Save(); }
            else File.WriteAllText(input, "<html><body><p>" + text + "</p></body></html>");
            byte[] source = File.ReadAllBytes(input), destination = { 1, 2, 3 };
            File.WriteAllBytes(output, destination);
            var runner = new OfficeWorkflowRunner();
            var conversion = await runner.RunAsync(new() {
                Operation = OfficeWorkflowOperation.Convert, InputPath = input, OutputPath = output,
                ConversionRouteId = route, FileConflict = OfficeFileConflictPolicy.Replace,
                Limits = new() { MaxOutputBytes = 1 }
            });
            Assert.False(conversion.Succeeded);
            var expected = Assert.Single(conversion.Diagnostics, d => d.Code == "WorkflowFailed");
            var assembly = await runner.AssemblePdfAsync(new() {
                Sources = [input], OutputPath = output, FileConflict = OfficeFileConflictPolicy.Replace,
                Limits = new() { MaxOutputBytes = 1 }
            });
            Assert.False(assembly.Succeeded);
            Assert.Equal(conversion.FailureKind, assembly.FailureKind);
            Assert.Equal(expected.Details["exceptionType"], Assert.Single(assembly.Diagnostics, d => d.Code == "PdfAssemblyFailed").Details["exceptionType"]);
            var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(conversion.ConversionEvidence);
            Assert.NotEmpty(evidence.Diagnostics);
            foreach (var finding in evidence.Diagnostics) {
                Assert.Contains(assembly.Diagnostics, d => d.Code == finding.Code && d.Message == finding.Message
                    && d.Format == finding.Format);
            }
            Assert.Equal(source, File.ReadAllBytes(input));
            Assert.Equal(destination, File.ReadAllBytes(output));
            Assert.Empty(Directory.GetFiles(root, ".*.tmp"));
        } finally { Directory.Delete(root, true); }
    }
}
