using System.Runtime.InteropServices;
using System.Security.Cryptography;
using OfficeIMO.IWork;
using OfficeIMO.Workflows.IWork;
using Xunit;

namespace OfficeIMO.Workflows.IWork.Tests;

public sealed partial class IWorkWorkflowTests {
    [Theory]
    [InlineData(null, "20,75")]
    [InlineData("", "20.75")]
    public async Task Pages_tables_use_the_shared_culture_unless_the_route_settings_name_one(string? routeCulture, string expected) {
        using var files = new Files("pages", "docx");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Corpus", "pages-created-tables-edited-v15.4.pages"), files.Input, overwrite: true);
        OfficeWorkflowRequest request = files.Request("pages-docx");
        request.ConversionOptions = new OfficeConversionOptions { Culture = System.Globalization.CultureInfo.GetCultureInfo("de-DE") };
        if (routeCulture != null) request.RouteOptions = new IWorkWorkflowOptions {
            ConversionOptions = new IWorkConversionOptions { Culture = System.Globalization.CultureInfo.GetCultureInfo(routeCulture) }
        };
        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.True(result.Succeeded, result.Summary);
        using var document = OfficeIMO.Word.WordDocument.Load(files.Output);
        Assert.Contains(document.Tables.SelectMany(table => table.Rows).SelectMany(row => row.Cells)
            .SelectMany(cell => cell.Paragraphs), paragraph => paragraph.Text == expected);
    }

    [Theory]
    [InlineData("pages", "docx")]
    [InlineData("numbers", "xlsx")]
    [InlineData("key", "pptx")]
    public async Task RegisteredEditableOutputsHonorNativeSavePasswords(string source, string target) {
        using var files = new Files(source, target);
        IWorkWorkflow.RegisterConversions();
        const string password = "synthetic-iwork-destination";
        var options = new OfficeConversionOptions {
            RouteOptions = new IWorkWorkflowOptions { ConversionOptions = new IWorkConversionOptions { KeepPartialEditableContent = true } },
            WordSave = target == "docx" ? new OfficeIMO.Word.WordSaveOptions { Password = password } : null,
            ExcelSave = target == "xlsx" ? new OfficeIMO.Excel.ExcelSaveOptions { Password = password } : null,
            PowerPointSave = target == "pptx" ? new OfficeIMO.PowerPoint.PowerPointSaveOptions { Password = password } : null
        };
        OfficeConversionReport report = await OfficeConverter.ConvertAsync(files.Input, files.Output, options);
        Assert.NotNull(report.OutputPath);
        Assert.Equal(new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 }, File.ReadAllBytes(files.Output).Take(8));
        if (target == "docx") { using var model = OfficeIMO.Word.WordDocument.Load(files.Output, new OfficeIMO.Word.WordLoadOptions { Password = password }); Assert.NotEmpty(model.Sections); }
        else if (target == "xlsx") { using var model = OfficeIMO.Excel.ExcelDocument.Load(files.Output, new OfficeIMO.Excel.ExcelLoadOptions { Password = password }); Assert.NotEmpty(model.Sheets); }
        else { using var model = OfficeIMO.PowerPoint.PowerPointDocument.Load(files.Output, new OfficeIMO.PowerPoint.PowerPointLoadOptions { Password = password }); Assert.NotEmpty(model.Slides); }
    }

    [Theory]
    [InlineData("pages", "pages-docx", "docx", false)]
    [InlineData("numbers", "numbers-xlsx", "xlsx", false)]
    [InlineData("key", "keynote-pptx", "pptx", false)]
    [InlineData("numbers", "numbers-xlsx", "xlsx", true)]
    public async Task Ordinary_batches_use_registered_routes_and_the_runners_captured_acceptance(string source, string route, string target, bool explicitRoute) {
        using var files = new Files(source, target);
        IWorkWorkflow.RegisterConversions();
        var outcomes = new List<OfficeBatchItemReport>();
        var request = new OfficeBatchOptions {
            InputPaths = [files.Input], OutputDirectory = Path.Combine(files.Root, "batch"), TargetExtension = "." + target,
            ConversionRouteId = explicitRoute ? route.ToUpperInvariant() : null,
            ConversionOptions = new() { PlainTextPdf = new OfficeIMO.Pdf.PdfTextImportOptions { TabSize = 4 },RouteOptions = new IWorkWorkflowOptions { ConversionOptions = new IWorkConversionOptions { KeepPartialEditableContent = true } } }
        };
        var result = (await OfficeConverter.ConvertBatchAsync(request, new BatchProgress(outcomes))).Summary;
        Assert.Equal(1, result.Completed);
        Assert.Equal(0, result.Skipped); Assert.Equal(0, result.Failed);
        var item = Assert.Single(outcomes);
        Assert.True(File.Exists(item.OutputPath), item.Summary);
        Assert.Contains(item.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ConversionOutputReopened);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Registered_batches_cannot_reuse_unfingerprinted_checkpoint_configuration(bool explicitRoute) {
        using var files = new Files("numbers", "xlsx");
        IWorkWorkflow.RegisterConversions();
        var request = new OfficeBatchOptions {
            InputPaths = [files.Input], OutputDirectory = Path.Combine(files.Root, "batch"), TargetExtension = ".xlsx",
            ResumeFrom = Path.Combine(files.Root, "state", "plan.json"), ConversionRouteId = explicitRoute ? "numbers-xlsx" : null
        };
        if (explicitRoute) {
            var error = await Assert.ThrowsAsync<NotSupportedException>(() => OfficeConverter.ConvertBatchAsync(request));
            Assert.Contains("without checkpoints", error.Message);
            Assert.False(Directory.Exists(request.OutputDirectory));
        } else {
            var outcomes = new List<OfficeBatchItemReport>();
            var result = (await OfficeConverter.ConvertBatchAsync(request, new BatchProgress(outcomes))).Summary;
            Assert.Equal(1, result.Failed); Assert.Equal(0, result.Completed); Assert.Equal(0, result.Skipped);
            Assert.Contains("without checkpoints", Assert.Single(outcomes).Summary);
            Assert.Empty(Directory.GetFiles(request.OutputDirectory));
        }
    }

    private sealed class BatchProgress(List<OfficeBatchItemReport> items) : IProgress<OfficeBatchItemReport> {
        public void Report(OfficeBatchItemReport value) { lock (items) items.Add(value); }
    }

    [Theory]
    [InlineData("pages", "pages-docx", "docx")]
    [InlineData("numbers", "numbers-xlsx", "xlsx")]
    [InlineData("key", "keynote-pptx", "pptx")]
    public async Task Registered_routes_publish_reopened_destinations_with_typed_source_evidence(string source, string route, string target) {
        using var files = new Files(source, target);
        OfficeWorkflowRunner runner = IWorkWorkflow.CreateRunner();
        Assert.Contains(runner.ConversionRoutes, item => item.Id == route && item.CanExecute);
        var request = files.Request(route);
        OfficeWorkflowResult result = await runner.RunAsync(request);
        Assert.True(result.Succeeded, result.Summary);
        Assert.True(File.Exists(files.Output));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "conversion-output-reopened");
        var snapshot = Assert.Single(result.Diagnostics, diagnostic => diagnostic.Code == "SourceSnapshot");
        Assert.Equal(Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(files.Input))), snapshot.Details["sha256"], ignoreCase: true);
        OfficeWorkflowConversionEvidence evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
        Assert.Equal("EditableReconstruction", evidence.Facts["projectionKind"]);
        if (source == "key") {
            Assert.Equal("True", evidence.Facts["partialEditableReconstruction"]);
            Assert.Contains(evidence.Diagnostics, d => d.Code == "IWORK_KEYNOTE_PARAGRAPH_PAGINATION_OMITTED");
        }
        int unitCount = int.Parse(evidence.Facts["sourceUnitCount"], System.Globalization.CultureInfo.InvariantCulture);
        int reconstructed = int.Parse(evidence.Facts["reconstructedSourceUnitCount"], System.Globalization.CultureInfo.InvariantCulture);
        int omitted = int.Parse(evidence.Facts["omittedSourceUnitCount"], System.Globalization.CultureInfo.InvariantCulture);
        int unassessed = int.Parse(evidence.Facts["unassessedSourceUnitCount"], System.Globalization.CultureInfo.InvariantCulture);
        Assert.True(reconstructed > 0);
        int formulas = int.Parse(evidence.Facts["sourceFormulaCellCount"], System.Globalization.CultureInfo.InvariantCulture);
        Assert.Equal(formulas, int.Parse(evidence.Facts["sourceCompleteFormulaExpressionCount"]) + int.Parse(evidence.Facts["sourceIncompleteFormulaExpressionCount"]) + int.Parse(evidence.Facts["sourceUnassessedFormulaExpressionCount"]));
        Assert.Equal(formulas, int.Parse(evidence.Facts["sourceCompleteFormulaCacheCount"]) + int.Parse(evidence.Facts["sourcePartialFormulaCacheCount"]) + int.Parse(evidence.Facts["sourceApproximateFormulaCacheCount"]) + int.Parse(evidence.Facts["sourceMissingFormulaCacheCount"]) + int.Parse(evidence.Facts["sourceUnassessedFormulaCacheCount"]));
        Assert.Equal(unitCount, reconstructed + omitted + unassessed);
        int referenceIssues = int.Parse(evidence.Facts["sourceReferenceIssueCount"]);
        Assert.Equal(referenceIssues, int.Parse(evidence.Facts["sourceMissingReferenceTargetCount"])
            + int.Parse(evidence.Facts["sourceMalformedReferenceCount"])
            + int.Parse(evidence.Facts["sourceRejectedReferenceSetCount"])
            + int.Parse(evidence.Facts["sourceUnexpectedReferenceTargetTypeCount"]));
        IWorkDocument coreSource = IWorkDocument.Load(files.Input);
        int declarationIssues = coreSource.Kind switch {
            IWorkDocumentKind.Pages => coreSource.ReadPages().SourceDeclarationIssues.Count,
            IWorkDocumentKind.Numbers => coreSource.ReadNumbers().SourceDeclarationIssues.Count,
            _ => coreSource.ReadKeynote().SourceDeclarationIssues.Count
        };
        Assert.Equal(declarationIssues, int.Parse(evidence.Facts["sourceDeclarationIssueCount"],
            System.Globalization.CultureInfo.InvariantCulture));
        IEnumerable<IWorkTable> tables = coreSource.Kind switch {
            IWorkDocumentKind.Pages => coreSource.ReadPages().Tables,
            IWorkDocumentKind.Numbers => coreSource.ReadNumbers().Sheets.SelectMany(sheet => sheet.Tables),
            _ => coreSource.ReadKeynote().Slides.SelectMany(slide => slide.Tables)
        };
        Assert.Equal(tables.Sum(table => table.Cells.Count(cell => cell.NumericValueIsApproximate)),
            int.Parse(evidence.Facts["approximateNumericCellCount"], System.Globalization.CultureInfo.InvariantCulture));
        Assert.Equal(tables.Sum(table => table.Cells.Count(cell => cell.HasDecodeError)),
            int.Parse(evidence.Facts["sourceCellIssueCount"], System.Globalization.CultureInfo.InvariantCulture));
        Assert.Contains(evidence.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Unassessed);
        Assert.ThrowsAny<OfficeConversionException>(evidence.ThrowIfLoss);
        Assert.Equal(new FileInfo(files.Input).Length, result.InputBytes);
    }

    [Fact]
    public async Task Wrong_type_style_evidence_survives_conversion_disposal_and_destination_reopen() {
        using var files = new Files("pages", "docx");
        // A paragraph body selects a character attribute whose target is a list style.
        byte[] storage = Join(B(3, System.Text.Encoding.UTF8.GetBytes("Value")),
            B(8, B(1, Join(V(1, 0), R(2, 3)))));
        byte[] records = Join(A(1, 10000, R(4, 2)), A(2, 2001, storage), A(3, 2023, []));
        WritePackage(files.Input, records);
        var runner = IWorkWorkflow.CreateRunner(conversionOptions: new IWorkConversionOptions {
            KeepPartialEditableContent = true
        });
        OfficeWorkflowResult result = await runner.RunAsync(files.Request("pages-docx"));
        Assert.True(result.Succeeded, result.Summary);
        var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
        Assert.Equal("1", evidence.Facts["sourceReferenceIssueCount"]);
        Assert.Equal("1", evidence.Facts["sourceUnexpectedReferenceTargetTypeCount"]);
        Assert.Equal("0", evidence.Facts["sourceMissingReferenceTargetCount"]);
        Assert.Equal("0", evidence.Facts["sourceMalformedReferenceCount"]);
        Assert.Equal("0", evidence.Facts["sourceRejectedReferenceSetCount"]);
        Assert.Contains(evidence.Diagnostics, d => d.Code == "IWORK_SOURCE_REFERENCES_UNRESOLVED"
            && d.LossKind == OfficeConversionLossKind.Unassessed);
        using var reopened = OfficeIMO.Word.WordDocument.Load(files.Output);
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Value");

    }

    [Fact]
    public async Task The_plain_runner_and_converter_convert_iWork_files_without_iWork_setup() {
        using var files = new Files("numbers", "xlsx");
        OfficeWorkflowRequest request = files.Request("numbers-xlsx");
        request.RouteOptions = null;
        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(request);
        Assert.True(result.Succeeded, result.Summary);
        using (var workbook = OfficeIMO.Excel.ExcelDocument.Load(files.Output)) Assert.NotEmpty(workbook.Sheets);

        OfficeWorkflow.RegisterConversions();
        IWorkWorkflow.RegisterConversions();
        string pdf = Path.ChangeExtension(files.Output, ".pdf");
        await OfficeConverter.ConvertAsync(files.Input, pdf);
        Assert.True(OfficeIMO.Pdf.PdfDocument.Load(pdf).Inspect().PageCount > 0);
    }

    [Fact]
    public async Task Registered_conversion_runner_runs_only_its_routes() {
        var runner = OfficeWorkflowRunner.ForRegisteredConversions(IWorkWorkflow.CreateRegistrations());
        Assert.Equal(
            IWorkWorkflow.CreateRegistrations().Select(registration => registration.RouteId).OrderBy(id => id, StringComparer.Ordinal),
            runner.ConversionRoutes.Select(route => route.Id).OrderBy(id => id, StringComparer.Ordinal));

        using var files = new Files("numbers", "xlsx");
        OfficeWorkflowResult converted = await runner.RunAsync(files.Request("numbers-xlsx"));
        Assert.True(converted.Succeeded, converted.Summary);
        Assert.NotNull(converted.ConversionEvidence);

        using var builtIn = new Files("numbers", "pdf");
        var request = builtIn.Request("docx-pdf");
        request.RouteOptions = null;
        OfficeWorkflowResult rejected = await runner.RunAsync(request);
        Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, rejected.FailureKind);
        Assert.False(File.Exists(builtIn.Output));

        string provenanceOutput = Path.ChangeExtension(builtIn.Output, ".copy.xlsx");
        var provenance = await runner.RunProvenanceAsync(new OfficeProvenanceWorkflowRequest {
            Operation = OfficeProvenanceWorkflowOperation.Remove, InputPath = files.Output, OutputPath = provenanceOutput
        });
        Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, provenance.FailureKind);
        Assert.False(File.Exists(provenanceOutput));
    }

    [Fact]
    public async Task Configured_policy_is_captured_and_unknown_visual_coverage_is_rejected() {
        using var files = new Files("pages", "docx");
        var policy = new IWorkConversionOptions { Mode = IWorkConversionMode.VisualOnly, RequireCompleteVisualCoverage = true };
        var reading = new IWorkLoadOptions();
        OfficeWorkflowRunner runner = IWorkWorkflow.CreateRunner(reading, policy);
        policy.RequireCompleteVisualCoverage = false;
        policy.Mode = IWorkConversionMode.EditableOnly;
        reading.MaxInputBytes = 1;
        var request = files.Request("pages-docx");
        request.RouteOptions = null; // Exercise the runner's captured policy.
        OfficeWorkflowResult result = await runner.RunAsync(request);
        Assert.False(result.Succeeded);
        Assert.Contains("complete", result.Summary, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(files.Output));
    }

    [Theory]
    [InlineData("numbers", "numbers-xlsx", "xlsx", true)]
    [InlineData("numbers", "numbers-xlsx", "xlsx", false)]
    [InlineData("pages", "pages-docx", "docx", false)]
    [InlineData("key", "keynote-pptx", "pptx", false)]
    public async Task Input_and_output_limits_keep_existing_destination_intact(string source, string route, string target, bool inputLimit) {
        using var files = new Files(source, target);
        byte[] existing = [1, 2, 3];
        File.WriteAllBytes(files.Output, existing);
        OfficeWorkflowRequest request = files.Request(route);
        request.FileConflict = OfficeFileConflictPolicy.Replace;
        if (inputLimit) request.Limits.MaxInputBytes = 1;
        else request.Limits.MaxOutputBytes = 32;
        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.False(result.Succeeded);
        Assert.Equal(existing, File.ReadAllBytes(files.Output));
        if (inputLimit) Assert.Null(result.ConversionEvidence);
        Assert.Equal(2, Directory.GetFiles(files.Root).Length);
        if (!inputLimit) {
            var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
            Assert.NotEmpty(evidence.Diagnostics);
            Assert.Matches("^[a-f0-9]{64}$", evidence.Facts["packageContentSha256"]);
            Assert.True(int.Parse(evidence.Facts["totalRecordCount"], System.Globalization.CultureInfo.InvariantCulture) > 0);
            foreach (var finding in evidence.Diagnostics)
                Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == finding.Code && diagnostic.Format == finding.Format
                    && diagnostic.LossKind == finding.LossKind);
        }
    }

    [Fact]
    public async Task Cancellation_after_registered_conversion_retains_completed_evidence() {
        using var files = new Files("pages", "docx");
        using var cancellation = new CancellationTokenSource();
        var converter = new OfficeWorkflowConversionRegistration("pages-docx", (input, output, limits, token) => {
            using var document = OfficeIMO.Word.WordDocument.Create();
            document.AddParagraph("Completed registered conversion");
            document.SaveAsync(output, cancellationToken: token).GetAwaiter().GetResult();
            cancellation.Cancel();
            return new(new EmptyReport(), new Dictionary<string, string> { ["producer"] = "registered-converter", ["stage"] = "decode" });
        });
        var request = files.Request("pages-docx"); request.RouteOptions = null;
        var result = await new OfficeWorkflowRunner(null, null, conversions: [converter]).RunAsync(request, cancellationToken: cancellation.Token);
        Assert.Equal(OfficeWorkflowStatus.Canceled, result.Status);
        var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
        Assert.Equal("registered-converter", evidence.Facts["producer"]);
        OfficeDiagnostic finding = Assert.Single(result.Diagnostics, item => item.Code == "ConversionEvidence");
        Assert.Equal(("convert", "decode"), (finding.Details["stage"], finding.Details["reportedStage"]));
        Assert.False(File.Exists(files.Output));
    }

    [Fact]
    public async Task Source_mutation_before_publication_is_rejected() {
        using var files = new Files("numbers", "xlsx");
        OfficeWorkflowRequest request = files.Request("numbers-xlsx");
        request.PublicationGuard = new MutatingGuard(files.Input);
        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.False(result.Succeeded);
        Assert.NotNull(result.ConversionEvidence);
        Assert.False(File.Exists(files.Output));
        Assert.Single(Directory.GetFiles(files.Root));
    }

    [Fact]
    public async Task Provider_zip_stream_uses_the_same_converter_and_publication_contract() {
        using var files = new Files("numbers", "xlsx");
        OfficeWorkflowRequest request = files.Request("numbers-xlsx");
        request.InputPath = "https://provider.invalid/budget";
        request.InputStream = new OfficeWorkflowStreamInput("budget.numbers", token => {
            token.ThrowIfCancellationRequested();
            return Task.FromResult<Stream>(File.OpenRead(files.Input));
        });
        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.True(result.Succeeded, result.Summary);
        Assert.NotNull(result.ConversionEvidence);
    }

    [Fact]
    public async Task Cancellation_does_not_publish() {
        using var files = new Files("numbers", "xlsx");
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(files.Request("numbers-xlsx"), cancellationToken: cancelled.Token);
        Assert.Equal(OfficeWorkflowStatus.Canceled, result.Status);
        Assert.False(File.Exists(files.Output));
    }

    [Fact]
    public async Task Registered_converter_cannot_publish_an_invalid_destination() {
        using var files = new Files("pages", "docx");
        var converter = new OfficeWorkflowConversionRegistration("pages-docx", (input, output, limits, token) => {
            output.Write(new byte[] { 1, 2, 3 });
            return new OfficeWorkflowConversionEvidence(new EmptyReport());
        });
        var runner = new OfficeWorkflowRunner(null, null, conversions: [converter]);
        OfficeWorkflowResult result = await runner.RunAsync(files.Request("pages-docx"));
        Assert.False(result.Succeeded);
        Assert.False(File.Exists(files.Output));
        Assert.Single(Directory.GetFiles(files.Root));
    }

    [Fact]
    public void Registration_rejects_duplicate_and_builtin_owners() {
        Assert.Throws<ArgumentException>(() => new OfficeWorkflowConversionRegistration("docx-pdf", (_, _, _, _) => new(new EmptyReport())));
        var registrations = IWorkWorkflow.CreateRegistrations();
        Assert.Throws<ArgumentException>(() => new OfficeWorkflowRunner(null, null, conversions: [registrations[0], registrations[0]]));
    }

    [Theory]
    [InlineData("pages", "pages-docx", "docx")]
    [InlineData("numbers", "numbers-xlsx", "xlsx")]
    [InlineData("key", "keynote-pptx", "pptx")]
    public async Task Unix_special_inputs_are_rejected_without_waiting_for_a_writer(string source, string route, string target) {
        if (OperatingSystem.IsWindows()) return;
        using var files = new Files(source, target);
        File.Delete(files.Input);
        Assert.Equal(0, MkFifo(files.Input, 0x180));
        OfficeWorkflowResult result = await Task.Run(() => IWorkWorkflow.CreateRunner().RunAsync(files.Request(route))).WaitAsync(TimeSpan.FromSeconds(2));
        Assert.False(result.Succeeded);
        Assert.Equal(OfficeWorkflowFailureKind.UnsupportedInput, result.FailureKind);
        Assert.False(File.Exists(files.Output));
    }

    [Theory]
    [InlineData("pdf", "pdf-docx", "docx")]
    [InlineData("docx", "docx-pdf", "pdf")]
    public async Task Builtin_conversion_siblings_reject_Unix_special_inputs(string source, string route, string target) {
        if (OperatingSystem.IsWindows()) return;
        using var files = new Files("numbers", target);
        string special = Path.ChangeExtension(files.Input, "." + source);
        Assert.Equal(0, MkFifo(special, 0x180));
        OfficeWorkflowRequest request = files.Request(route);
        request.InputPath = special;
        OfficeWorkflowResult result = await Task.Run(() => new OfficeWorkflowRunner().RunAsync(request)).WaitAsync(TimeSpan.FromSeconds(2));
        Assert.False(result.Succeeded);
        Assert.False(File.Exists(files.Output));
    }

    [Fact]
    public async Task A_selected_local_symlink_keeps_its_regular_source_identity() {
        if (OperatingSystem.IsWindows()) return;
        using var files = new Files("numbers", "xlsx");
        string selected = Path.Combine(files.Root, "selected.numbers");
        File.CreateSymbolicLink(selected, files.Input);
        OfficeWorkflowRequest request = files.Request("numbers-xlsx");
        request.InputPath = selected;
        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.True(result.Succeeded, result.Summary);
        Assert.True(File.Exists(files.Output));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Cancellation_during_capture_or_output_validation_does_not_publish(bool duringValidation) {
        using var files = new Files("numbers", "xlsx");
        using var cancellation = new CancellationTokenSource();
        OfficeWorkflowRequest request = files.Request("numbers-xlsx");
        if (!duringValidation) request.InputStream = new OfficeWorkflowStreamInput("source.numbers", _ =>
            Task.FromResult<Stream>(new CancellingInput(File.ReadAllBytes(files.Input), cancellation)));
        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request,
            new InlineProgress(update => { if (duringValidation && update.Stage == "validate-output") cancellation.Cancel(); }), cancellation.Token);
        Assert.Equal(OfficeWorkflowStatus.Canceled, result.Status);
        Assert.False(File.Exists(files.Output));
        Assert.Single(Directory.GetFiles(files.Root));
        if (duringValidation) Assert.NotNull(result.ConversionEvidence);
        else Assert.Null(result.ConversionEvidence);
    }

    [Fact]
    public async Task Unconfirmed_provider_output_retains_fidelity_and_reopenable_recovery() {
        using var files = new Files("numbers", "xlsx");
        var store = new OfficeWorkflowOutputRecoveryStore(Path.Combine(files.Root, "recovery"));
        OfficeWorkflowRequest request = files.Request("numbers-xlsx");
        request.OutputPath = "content://provider/selected";
        request.FileConflict = OfficeFileConflictPolicy.Replace;
        request.OutputStream = new OfficeWorkflowStreamOutput("selected.xlsx", _ => Task.FromResult<Stream>(new MemoryStream()),
            _ => throw new IOException("Provider write failed."), store);
        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.Equal(OfficeWorkflowStatus.Unconfirmed, result.Status);
        Assert.True(result.ConversionEvidence!.HasLoss);
        var recovery = Assert.Single(store.GetRecoveries());
        await store.VerifyAsync(recovery);
        using (var workbook = OfficeIMO.Excel.ExcelDocument.Load(recovery.FilePath)) Assert.Single(workbook.Sheets);
        store.Discard(recovery);
    }

    private sealed class CancellingInput(byte[] bytes, CancellationTokenSource cancellation) : MemoryStream(bytes) {
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken token) {
            cancellation.Cancel();
            token.ThrowIfCancellationRequested();
            return base.ReadAsync(buffer, offset, count, token);
        }
    }

    private sealed class InlineProgress(Action<OfficeWorkflowProgress> report) : IProgress<OfficeWorkflowProgress> {
        public void Report(OfficeWorkflowProgress value) => report(value);
    }

    [DllImport("libc", EntryPoint = "mkfifo", SetLastError = true)]
    private static extern int MkFifo(string path, uint mode);

    [Fact]
    public async Task Request_acceptance_is_snapshotted_before_provider_capture() {
        using var files = new Files("pages", "docx");
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var proceed = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var settings = new IWorkWorkflowOptions {
            ConversionOptions = new IWorkConversionOptions { Mode = IWorkConversionMode.VisualOnly, RequireCompleteVisualCoverage = false }
        };
        OfficeWorkflowRequest request = files.Request("pages-docx");
        request.RouteOptions = settings;
        request.InputStream = new OfficeWorkflowStreamInput("source.pages", async token => {
            entered.TrySetResult();
            await proceed.Task.WaitAsync(token);
            return File.OpenRead(files.Input);
        });
        Task<OfficeWorkflowResult> run = IWorkWorkflow.CreateRunner().RunAsync(request);
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(5));
        settings.ConversionOptions.Mode = IWorkConversionMode.EditableOnly;
        settings.ConversionOptions.RequireCompleteVisualCoverage = true;
        settings.ReadOptions.MaxInputBytes = 1;
        proceed.SetResult();
        OfficeWorkflowResult result = await run;
        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal("VisualFallback", result.ConversionEvidence!.Facts["projectionKind"]);
        Assert.Contains(result.ConversionEvidence.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Theory]
    [InlineData("pages-docx")]
    [InlineData("docx-pdf")]
    public async Task Wrong_settings_contract_is_rejected_before_opening_input(string route) {
        using var files = new Files("pages", route == "docx-pdf" ? "pdf" : "docx");
        bool opened = false;
        OfficeWorkflowRequest request = files.Request(route);
        request.InputStream = new OfficeWorkflowStreamInput(route == "docx-pdf" ? "source.docx" : "source.pages", _ => {
            opened = true;
            return Task.FromResult<Stream>(File.OpenRead(files.Input));
        });
        request.RouteOptions = new OtherSettings();
        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, result.FailureKind);
        Assert.False(opened);
        Assert.False(File.Exists(files.Output));
    }

    [Fact]
    public void Conversion_settings_snapshots_are_independent_from_the_caller() {
        var settings = new IWorkWorkflowOptions();
        var builder = (new OfficeWorkflowRequest
{
    Operation = OfficeWorkflowOperation.Convert,
    InputPath = "source.pages",
    ConversionRouteId = "pages-docx",
    OutputPath = "output.docx",
    ConversionOptions = new OfficeConversionOptions
    {
        RouteOptions = settings
    }
});
        var capturedOptions = builder.ConversionOptions!.Clone();
        settings.ConversionOptions.KeepPartialEditableContent = true;
        var captured = Assert.IsType<IWorkWorkflowOptions>(capturedOptions.RouteOptions);
        Assert.False(captured.ConversionOptions.KeepPartialEditableContent);
        Assert.True(captured.ConversionOptions.RequireCompleteVisualCoverage);
    }

    private sealed class OtherSettings : IOfficeConversionRouteOptions {
        public IOfficeConversionRouteOptions Clone() => new OtherSettings();
        public IOfficeConversionRouteOptions Snapshot() => new OtherSettings();
    }

    private sealed class EmptyReport : OfficeConversionReport {
        protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
        private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics => Array.Empty<OfficeDiagnostic>();
        public override bool HasLoss => false;
    }

    private sealed class MutatingGuard(string path) : IOfficePublicationGuard {
        public Task<bool> CanPublishAsync(string outputPath, bool isDirectory, CancellationToken token) {
            File.AppendAllText(path, "changed");
            return Task.FromResult(true);
        }
    }

    private sealed class Files : IDisposable {
        public Files(string source, string target) {
            Root = Path.Combine(Path.GetTempPath(), "officeimo-iwork-workflow-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Root);
            Input = Path.Combine(Root, "source." + source);
            Output = Path.Combine(Root, "output." + target);
            File.Copy(Path.Combine(AppContext.BaseDirectory, "Corpus", source == "key" ? "tabledeck.key" : "simple." + source), Input);
        }
        public string Root { get; }
        public string Input { get; }
        public string Output { get; }
        public OfficeWorkflowRequest Request(string route) => new() { InputPath = Input, OutputPath = Output,
            Operation = OfficeWorkflowOperation.Convert, ConversionRouteId = route,
            RouteOptions = new IWorkWorkflowOptions {
                ConversionOptions = new() { KeepPartialEditableContent = true, RequireCompleteVisualCoverage = true }
            } };
        public void Dispose() => Directory.Delete(Root, recursive: true);
    }
}
