using OfficeIMO.Pdf;
using OfficeIMO.Project;
using OfficeIMO.Studio.Features.Shell;
using OfficeIMO.Studio.Features.Workflows;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Tests;

public sealed class WorkflowViewModelTests {
    [Fact]
    public async Task PrintPreviewBuildsRenderedMultiPageSheets() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "print.pdf");
        PdfDocument.Create(document => {
            document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(600)).Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("First")))));
            document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600), global::OfficeIMO.OfficeLength.Points(400)).Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Second")))));
            document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(620)).Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Third")))));
        }).Save(input);

        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            using var viewModel = new PrintPreviewViewModel(_ => Task.FromResult<string?>(input));
            await viewModel.ChooseInputCommand.ExecuteAsync(null);
            viewModel.SelectedPagesPerSheet = viewModel.PagesPerSheetChoices.Single(choice => choice.Value == 2);
            await viewModel.BuildPreviewCommand.ExecuteAsync(null);

            Assert.True(viewModel.HasPreview);
            Assert.Equal(2, viewModel.Sheets.Count);
            Assert.Equal(2, viewModel.Sheets[0].Placements.Count);
            Assert.Single(viewModel.Sheets[1].Placements);
            Assert.All(viewModel.Sheets, sheet => Assert.NotNull(sheet.Image));
            Assert.StartsWith("Print preview ready", viewModel.Status, StringComparison.Ordinal);
            return true;
        }, CancellationToken.None);
    }

    [Fact]
    public async Task PrintPreviewRejectsAnUnboundedAllPagesRequest() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "large-print.pdf");
        PdfDocument.Create(document => {
            for (int pageNumber = 0; pageNumber <= PrintPreviewViewModel.MaximumPreviewPages; pageNumber++) {
                document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(600)));
            }
        }).Save(input);

        using var viewModel = new PrintPreviewViewModel(_ => Task.FromResult<string?>(input)) { InputPath = input };
        await viewModel.BuildPreviewCommand.ExecuteAsync(null);

        Assert.False(viewModel.HasPreview);
        Assert.Empty(viewModel.Sheets);
        Assert.Contains("limited", viewModel.Status, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ShellSwitchesBetweenPrimaryDestinationsAndDocumentModesWithoutChangingDocumentState() {
        using var viewModel = new MainWindowViewModel(_ => Task.FromResult<string?>(null));

        Assert.True(viewModel.IsHomeMode);
        viewModel.ShowToolsCommand.Execute(null);
        Assert.True(viewModel.IsToolsMode);
        viewModel.ShowOcrCommand.Execute(null);
        Assert.True(viewModel.IsOcrMode);
        viewModel.ShowJobsCommand.Execute(null);
        Assert.True(viewModel.IsJobsMode);
        viewModel.ShowPdfWorkspaceCommand.Execute(null);
        Assert.True(viewModel.IsPdfWorkspaceMode);
        Assert.False(viewModel.IsHomeMode);
        viewModel.ShowAnnotateModeCommand.Execute(null);
        Assert.True(viewModel.IsAnnotateDocumentMode);
        viewModel.ShowPagesModeCommand.Execute(null);
        Assert.True(viewModel.IsPagesDocumentMode);
        viewModel.ShowConversionWorkbenchCommand.Execute(null);
        Assert.True(viewModel.IsConversionMode);
        Assert.False(viewModel.IsPdfWorkspaceMode);
        viewModel.ShowPrintPreviewCommand.Execute(null);
        Assert.True(viewModel.IsOutputMode);
        Assert.True(viewModel.OutputWorkbench.IsPrintPreview);
        viewModel.ShowPageExportCommand.Execute(null);
        Assert.True(viewModel.IsOutputMode);
        Assert.True(viewModel.OutputWorkbench.IsPageExport);
        viewModel.ShowAssemblyCommand.Execute(null);
        Assert.True(viewModel.OutputWorkbench.IsAssembly);
        viewModel.ShowDocumentHealthCommand.Execute(null);
        Assert.True(viewModel.IsDocumentHealthMode);
        Assert.Equal(OfficeWorkflowOperation.Repair, viewModel.DocumentHealth.SelectedOperation.Value);
        viewModel.ShowInspectCommand.Execute(null);
        Assert.Equal(OfficeWorkflowOperation.Inspect, viewModel.DocumentHealth.SelectedOperation.Value);
        viewModel.ShowRepairPlanCommand.Execute(null);
        Assert.Equal(OfficeWorkflowOperation.RepairPlan, viewModel.DocumentHealth.SelectedOperation.Value);
        viewModel.ShowSanitizeCommand.Execute(null);
        Assert.Equal(OfficeWorkflowOperation.Sanitize, viewModel.DocumentHealth.SelectedOperation.Value);
        viewModel.ShowPdfWorkspaceCommand.Execute(null);
        Assert.True(viewModel.IsPdfWorkspaceMode);
        Assert.False(viewModel.HasDocument);
        viewModel.ShowHomeCommand.Execute(null);
        Assert.True(viewModel.IsHomeMode);
    }

    [Fact]
    public async Task OutputWorkbenchExportsPagesAndAssemblesOrderedPdfs() {
        using var scope = new TestDirectory();
        string first = Path.Combine(scope.Path, "first.pdf");
        string second = Path.Combine(scope.Path, "second.pdf");
        string imageFolder = Path.Combine(scope.Path, "images");
        string assembled = Path.Combine(scope.Path, "assembled.pdf");
        PdfDocument.Create(document => {
            document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(600)));
            document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(600)));
        }).Save(first);
        PdfDocument.Create(document => document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(700)))).Save(second);

        using var pageExport = new PageImageExportViewModel(
            _ => Task.FromResult<string?>(first),
            _ => Task.FromResult<string?>(imageFolder));
        await pageExport.ChooseInputCommand.ExecuteAsync(null);
        await pageExport.ChooseOutputDirectoryCommand.ExecuteAsync(null);
        pageExport.Pages = "2";
        await pageExport.ExportCommand.ExecuteAsync(null);

        Assert.True(pageExport.HasOutput);
        Assert.True(pageExport.HasBrowsableOutput);
        Assert.StartsWith(Path.GetFullPath(imageFolder) + Path.DirectorySeparatorChar, pageExport.PublishedDirectory!);
        Assert.Single(Directory.GetFiles(pageExport.PublishedDirectory!, "*.png"));

        pageExport.PublishedDirectory = "content://provider/exported-pages";
        Assert.True(pageExport.HasOutput);
        Assert.False(pageExport.HasBrowsableOutput);

        using var assembly = new PdfAssemblyViewModel(
            _ => Task.FromResult<IReadOnlyList<string>>([first, second]),
            _ => Task.FromResult<string?>(null),
            _ => Task.FromResult<string?>(assembled));
        await assembly.AddFilesCommand.ExecuteAsync(null);
        await assembly.ChooseOutputCommand.ExecuteAsync(null);
        await assembly.RunCommand.ExecuteAsync(null);

        Assert.True(assembly.HasOutput);
        Assert.Equal(3, PdfDocument.Load(new System.IO.MemoryStream(File.ReadAllBytes(assembly.PublishedPath!))).Pages.Count);
    }

    [Fact]
    public async Task GuidedRepairProgressesThroughFilesOptionsAndReviewWithHonestLabels() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600), global::OfficeIMO.OfficeLength.Points(800)))).Save(input);
        using var viewModel = new DocumentHealthViewModel(
            _ => Task.FromResult<string?>(input),
            _ => Task.FromResult<string?>(scope.Path));

        viewModel.PrepareRepairWorkflow();
        Assert.Equal("Repair PDF", viewModel.WorkbenchTitle);
        Assert.Equal("Run repair", viewModel.RunActionLabel);
        Assert.Equal(GuidedWorkflowStep.Files, viewModel.CurrentStep);
        Assert.False(viewModel.ContinueCommand.CanExecute(null));

        await viewModel.ChooseInputCommand.ExecuteAsync(null);
        Assert.True(viewModel.ContinueCommand.CanExecute(null));
        viewModel.ContinueCommand.Execute(null);
        Assert.Equal(GuidedWorkflowStep.Options, viewModel.CurrentStep);
        viewModel.ContinueCommand.Execute(null);
        Assert.Equal(GuidedWorkflowStep.Review, viewModel.CurrentStep);
        Assert.EndsWith("source.repaired.pdf", viewModel.OutputPreviewPath, StringComparison.OrdinalIgnoreCase);

        viewModel.BackCommand.Execute(null);
        Assert.Equal(GuidedWorkflowStep.Options, viewModel.CurrentStep);
    }

    [Fact]
    public async Task CompareRequiresBothFilesAndUsesComparisonOutput() {
        using var scope = new TestDirectory();
        string first = Path.Combine(scope.Path, "first.pdf");
        string second = Path.Combine(scope.Path, "second.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600), global::OfficeIMO.OfficeLength.Points(800)))).Save(first);
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600), global::OfficeIMO.OfficeLength.Points(800)))).Save(second);
        var picks = new Queue<string>([first, second]);
        using var viewModel = new DocumentHealthViewModel(
            _ => Task.FromResult<string?>(picks.Dequeue()),
            _ => Task.FromResult<string?>(scope.Path));

        viewModel.PrepareWorkflow(OfficeWorkflowOperation.Compare);
        await viewModel.ChooseInputCommand.ExecuteAsync(null);
        Assert.False(viewModel.ContinueCommand.CanExecute(null));
        await viewModel.ChooseComparisonCommand.ExecuteAsync(null);

        Assert.True(viewModel.ContinueCommand.CanExecute(null));
        Assert.Equal("Compare PDFs", viewModel.WorkbenchTitle);
        Assert.Equal("Run compare", viewModel.RunActionLabel);
        Assert.EndsWith("first.comparison.html", viewModel.OutputPreviewPath, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task ConversionWorkbenchRunsProjectExportsAndShowsProjectionWarnings() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            using var scope = new TestDirectory();
            string input = Path.Combine(scope.Path, "schedule.xml");
            using var plan = ProjectDocument.Create();
            plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
            var task = plan.Tasks.Add("Review");
            task.Duration = ProjectDuration.WorkingDays(2);
            var worker = plan.Resources.AddWork("Reviewer");
            plan.Assignments.Add(task, worker, ProjectUnits.Percent(100));
            plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
            plan.Save(input);
            async Task<ConversionJobViewModel> Run(string route, string file, string folder) {
                using var queue = new ConversionWorkbenchViewModel(
                    _ => Task.FromResult<IReadOnlyList<string>>([file]),
                    _ => Task.FromResult<string?>(Directory.CreateDirectory(Path.Combine(scope.Path, folder)).FullName));
                queue.SelectedRoute = queue.Routes.Single(choice => choice.Route.Id == route);
                await queue.AddFilesCommand.ExecuteAsync(null);
                await queue.ChooseOutputFolderCommand.ExecuteAsync(null);
                await queue.RunQueueCommand.ExecuteAsync(null);
                var job = Assert.Single(queue.Jobs);
                Assert.True(File.Exists(job.OutputPath), job.Status);
                Assert.Contains(job.Diagnostics, d => d.Code == "conversion-output-reopened");
                return job;
            }
            var created = await Run("project-xml-mpp", input, "native");
            var exported = await Run("project-xml", created.OutputPath!, "export");
            Assert.Contains(exported.Diagnostics, d => d.Code == "PROJECT_NATIVE_PRESENTATION_LOSS");
            using var restored = ProjectDocument.Load(exported.OutputPath!);
            Assert.Equal("Review", restored.Tasks.GetByUid(task.Uid).Name);
            var report = await Run("project-xlsx", created.OutputPath!, "report");
            Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_TABLE_PROJECTION");
            foreach (var format in new[] { "pdf", "html", "docx", "pptx" }) {
                var gantt = await Run("project-" + format, created.OutputPath!, format);
                Assert.Contains(gantt.Diagnostics, d => d.Code == "PROJECT_STORED_REPORT");
            }
            return true;
        }, CancellationToken.None);
    }

    [Fact]
    public async Task ConversionWorkbenchRunsMatchingFilesAndSurfacesReopenEvidence() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            using var scope = new TestDirectory();
            string input = Path.Combine(scope.Path, "source.html");
            await File.WriteAllTextAsync(input, "<!doctype html><html><body><h1>Studio conversion</h1></body></html>");
            using var viewModel = new ConversionWorkbenchViewModel(
                _ => Task.FromResult<IReadOnlyList<string>>([input]),
                _ => Task.FromResult<string?>(scope.Path));
            viewModel.SelectedRoute = viewModel.Routes.Single(route => route.Route.Id == "html-pdf");

            await viewModel.AddFilesCommand.ExecuteAsync(null);
            await viewModel.ChooseOutputFolderCommand.ExecuteAsync(null);
            await viewModel.RunQueueCommand.ExecuteAsync(null);

            ConversionJobViewModel job = Assert.Single(viewModel.Jobs);
            Assert.Equal("Completed", job.Status);
            Assert.NotNull(job.OutputPath);
            Assert.True(File.Exists(job.OutputPath));
            Assert.Contains(job.Diagnostics, diagnostic => diagnostic.Code == "conversion-output-reopened");
            Assert.Contains("1 completed", viewModel.Status, StringComparison.OrdinalIgnoreCase);
            return true;
        }, CancellationToken.None);
    }

    [Fact]
    public async Task PickedInputsUseTheirOwnRouteAndUnsupportedInputsRemainVisibleUntilDismissed() {
        using var scope = new TestDirectory();
        string text = Path.Combine(scope.Path, "notes.txt");
        string unknown = Path.Combine(scope.Path, "archive.xyz");
        await File.WriteAllTextAsync(text, "not a Word document");
        await File.WriteAllTextAsync(unknown, "no conversion exists");
        using var viewModel = new ConversionWorkbenchViewModel(
            _ => Task.FromResult<IReadOnlyList<string>>([text, unknown]),
            _ => Task.FromResult<string?>(scope.Path));
        viewModel.SelectedRoute = viewModel.Routes.Single(route => route.Route.Id == "docx-pdf");

        await viewModel.AddFilesCommand.ExecuteAsync(null);

        // Files are added first; the conversion follows each file's format instead of the preselected route.
        Assert.Equal("txt-pdf", Assert.Single(viewModel.Jobs).Route.Route.Id);
        Assert.True(viewModel.HasUnmatchedInputs);
        Assert.Empty(viewModel.MatchingInputRoutes);
        Assert.Equal(viewModel.UnmatchedInputMessage, viewModel.Status);
        viewModel.DismissUnmatchedInputsCommand.Execute(null);
        Assert.False(viewModel.HasUnmatchedInputs);
        Assert.Single(viewModel.Jobs);
    }

    [Fact]
    public async Task CodecDependentRoutesAreUnavailableForPickingDroppingAndTargeting() {
        using var scope = new TestDirectory();
        OfficeWorkflowRoute route = Assert.Single(OfficeWorkflowCatalog.Routes, item => item.RequiresImageCodec);
        string[] paths = route.SourceExtensions.Select(extension => Path.Combine(scope.Path, "image" + extension)).ToArray();
        using var viewModel = new ConversionWorkbenchViewModel(
            _ => Task.FromResult<IReadOnlyList<string>>(paths),
            _ => Task.FromResult<string?>(scope.Path));

        Assert.DoesNotContain(viewModel.Routes, choice => choice.Route.RequiresImageCodec);
        await viewModel.AddFilesCommand.ExecuteAsync(null);
        Assert.Empty(viewModel.Jobs);
        Assert.True(viewModel.HasUnmatchedInputs);
        Assert.Empty(viewModel.MatchingInputRoutes);
        viewModel.DismissUnmatchedInputsCommand.Execute(null);

        Assert.True(viewModel.AddDroppedPaths(paths));
        Assert.Empty(viewModel.Jobs);
        Assert.True(viewModel.HasUnmatchedInputs);
        Assert.Empty(viewModel.MatchingInputRoutes);
        Assert.All(paths, path => Assert.False(viewModel.QueueForTarget(path, route.TargetExtension)));
        Assert.Empty(viewModel.Jobs);
    }

    [Theory]
    [InlineData("docx-pdf", "txt-pdf")]
    [InlineData("html-pdf", "html-pdf")]
    [InlineData("txt-pdf", "txt-pdf")]
    public void DroppedConvertibleInputsUseTheirExecutableRoutes(string selectedRoute, string textRoute) {
        using var scope = new TestDirectory();
        using var viewModel = new ConversionWorkbenchViewModel(
            _ => Task.FromResult<IReadOnlyList<string>>([]),
            _ => Task.FromResult<string?>(scope.Path));
        viewModel.SelectedRoute = viewModel.Routes.Single(route => route.Route.Id == selectedRoute);
        string html = Path.Combine(scope.Path, "page.html");
        string text = Path.Combine(scope.Path, "notes.txt");

        Assert.True(viewModel.AddDroppedPaths([html, text]));

        Assert.Equal(2, viewModel.Jobs.Count);
        Assert.Equal(textRoute, viewModel.Jobs.Single(job => job.InputPath == text).Route.Route.Id);
        Assert.Equal("html-pdf", viewModel.Jobs.Single(job => job.InputPath == html).Route.Route.Id);
        Assert.All(viewModel.Jobs, job => Assert.Contains(
            Path.GetExtension(job.InputPath), job.Route.Route.SourceExtensions, StringComparer.OrdinalIgnoreCase));
        Assert.False(viewModel.HasUnmatchedInputs);
    }

    [Theory]
    [InlineData("notes.txt", ".pdf", "txt-pdf")]
    [InlineData("page.html", ".pdf", "html-pdf")]
    [InlineData("report.pdf", ".docx", "pdf-docx")]
    public void TargetedConversionUsesTheSharedExtensionDefault(string name, string target, string expectedRoute) {
        using var scope = new TestDirectory();
        using var viewModel = new ConversionWorkbenchViewModel(
            _ => Task.FromResult<IReadOnlyList<string>>([]),
            _ => Task.FromResult<string?>(scope.Path));

        Assert.True(viewModel.QueueForTarget(Path.Combine(scope.Path, name), target));

        Assert.Equal(expectedRoute, Assert.Single(viewModel.Jobs).Route.Route.Id);
        Assert.False(viewModel.HasUnmatchedInputs);
    }

    [Fact]
    public void AmbiguousDroppedPdfWaitsForAnExplicitRouteChoice() {
        using var scope = new TestDirectory();
        using var viewModel = new ConversionWorkbenchViewModel(
            _ => Task.FromResult<IReadOnlyList<string>>([]),
            _ => Task.FromResult<string?>(scope.Path));
        viewModel.SelectedRoute = viewModel.Routes.Single(route => route.Route.Id == "docx-pdf");

        Assert.True(viewModel.AddDroppedPaths([Path.Combine(scope.Path, "report.pdf")]));

        Assert.Empty(viewModel.Jobs);
        Assert.True(viewModel.HasUnmatchedInputs);
        Assert.Contains(viewModel.MatchingInputRoutes, choice => choice.Route.Id == "pdf-docx");
    }

    [Fact]
    public async Task ConversionQueueEnforcesOwnerBatchLimitBeforeRun() {
        string[] paths = Enumerable.Range(1, OfficeWorkflowRunner.MaximumBatchRequestCount + 1)
            .Select(index => Path.Combine(Path.GetTempPath(), $"source-{index}.docx"))
            .ToArray();
        using var viewModel = new ConversionWorkbenchViewModel(
            _ => Task.FromResult<IReadOnlyList<string>>(paths),
            _ => Task.FromResult<string?>(null));
        viewModel.SelectedRoute = viewModel.Routes.Single(route => route.Route.Id == "docx-pdf");

        await viewModel.AddFilesCommand.ExecuteAsync(null);

        Assert.Equal(OfficeWorkflowRunner.MaximumBatchRequestCount, viewModel.Jobs.Count);
        Assert.Contains("limited", viewModel.Status, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(OfficeWorkflowRunner.MaximumBatchRequestCount.ToString(), viewModel.Status, StringComparison.Ordinal);
    }

    [Fact]
    public async Task DocumentHealthInspectionPopulatesReadableBeforeReport() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Content(content => content.Item(item =>
            item.Paragraph(paragraph => paragraph.AddText("Studio health")))))).Save(input);
        using var viewModel = new DocumentHealthViewModel(
            _ => Task.FromResult<string?>(input),
            _ => Task.FromResult<string?>(scope.Path));

        await viewModel.ChooseInputCommand.ExecuteAsync(null);
        await viewModel.RunCommand.ExecuteAsync(null);

        Assert.Equal("Completed", viewModel.Status);
        Assert.Contains("1 page", viewModel.BeforeSummary, StringComparison.Ordinal);
        Assert.Equal("No artifact was written.", viewModel.AfterSummary);
        Assert.False(viewModel.HasOutput);
    }

    [Fact]
    public async Task RepairPlanRemainsReportOnly() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600), global::OfficeIMO.OfficeLength.Points(800)))).Save(input);
        using var viewModel = new DocumentHealthViewModel(
            _ => Task.FromResult<string?>(input),
            _ => Task.FromResult<string?>(scope.Path));
        viewModel.SelectedOperation = viewModel.Operations.Single(operation => operation.Value == OfficeWorkflowOperation.RepairPlan);
        await viewModel.ChooseInputCommand.ExecuteAsync(null);

        await viewModel.RunCommand.ExecuteAsync(null);

        Assert.Equal("Completed", viewModel.Status);
        Assert.False(viewModel.HasOutput);
        Assert.Contains("not needed", viewModel.Summary, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task FailedRunClearsPreviousHealthEvidenceAndUsesFailureState() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600), global::OfficeIMO.OfficeLength.Points(800)))).Save(input);
        using var viewModel = new DocumentHealthViewModel(
            _ => Task.FromResult<string?>(input),
            _ => Task.FromResult<string?>(scope.Path));
        await viewModel.ChooseInputCommand.ExecuteAsync(null);
        await viewModel.RunCommand.ExecuteAsync(null);
        Assert.True(viewModel.HasHealthReport);
        Assert.True(viewModel.IsResultSuccessful);

        viewModel.InputPath = Path.Combine(scope.Path, "missing.pdf");
        await viewModel.RunCommand.ExecuteAsync(null);

        Assert.True(viewModel.IsResultFailed);
        Assert.False(viewModel.IsResultSuccessful);
        Assert.False(viewModel.HasHealthReport);
        Assert.Equal("—", viewModel.BeforeSummary);
        Assert.Equal("—", viewModel.AfterSummary);
        Assert.Contains("failed", viewModel.Summary, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task ConversionQueueCannotMutateWhileRunningAndDisposeCancelsWithoutRacingFinally() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.html");
        await File.WriteAllTextAsync(input, "<!doctype html><html><body><p>Queued</p></body></html>");
        var runner = new BlockingWorkflowRunner();
        var viewModel = new ConversionWorkbenchViewModel(
            _ => Task.FromResult<IReadOnlyList<string>>([input]),
            _ => Task.FromResult<string?>(scope.Path),
            runner);
        viewModel.SelectedRoute = viewModel.Routes.Single(route => route.Route.Id == "html-pdf");
        await viewModel.AddFilesCommand.ExecuteAsync(null);

        Task run = viewModel.RunQueueCommand.ExecuteAsync(null);
        await runner.Started.Task.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.True(viewModel.IsBusy);
        Assert.False(viewModel.AddFilesCommand.CanExecute(null));
        Assert.False(viewModel.RemoveSelectedCommand.CanExecute(null));
        Assert.False(viewModel.ClearQueueCommand.CanExecute(null));
        viewModel.RemoveSelectedCommand.Execute(null);
        Assert.Single(viewModel.Jobs);

        viewModel.Dispose();
        await run.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.False(viewModel.IsBusy);
        Assert.Equal("Cancelled", Assert.Single(viewModel.Jobs).Status);
    }

    [Fact]
    public async Task DocumentHealthDisposeCancelsWithoutRacingFinally() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.pdf");
        PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600), global::OfficeIMO.OfficeLength.Points(800)))).Save(input);
        var runner = new BlockingWorkflowRunner();
        var viewModel = new DocumentHealthViewModel(
            _ => Task.FromResult<string?>(input),
            _ => Task.FromResult<string?>(scope.Path),
            runner);
        await viewModel.ChooseInputCommand.ExecuteAsync(null);

        Task run = viewModel.RunCommand.ExecuteAsync(null);
        await runner.Started.Task.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.True(viewModel.IsBusy);

        viewModel.PrepareWorkflow(OfficeWorkflowOperation.Compare);

        Assert.Equal(OfficeWorkflowOperation.Inspect, viewModel.SelectedOperation.Value);

        viewModel.Dispose();
        await run.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.False(viewModel.IsBusy);
        Assert.Equal("Cancelled", viewModel.Status);
    }

    private sealed class BlockingWorkflowRunner : IOfficeWorkflowRunner {
        private readonly OfficeWorkflowRunner _owner = new();

        public TaskCompletionSource Started { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public async Task<OfficeWorkflowResult> RunAsync(
            OfficeWorkflowRequest request,
            IProgress<OfficeWorkflowProgress>? progress = null,
            CancellationToken cancellationToken = default) {
            Started.TrySetResult();
            try {
                await Task.Delay(Timeout.InfiniteTimeSpan, cancellationToken);
            } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
                // Delegate to the owner so the host observes its normal typed cancelled result.
            }
            return await _owner.RunAsync(request, progress, cancellationToken);
        }

        public async Task<IReadOnlyList<OfficeWorkflowResult>> RunBatchAsync(
            IEnumerable<OfficeWorkflowRequest> requests,
            IProgress<OfficeWorkflowProgress>? progress = null,
            CancellationToken cancellationToken = default) {
            Started.TrySetResult();
            try {
                await Task.Delay(Timeout.InfiniteTimeSpan, cancellationToken);
            } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
                // Delegate to the owner so the host observes its normal typed cancelled batch.
            }
            return await _owner.RunBatchAsync(requests, progress, cancellationToken);
        }
    }

    private sealed class TestDirectory : IDisposable {
        public TestDirectory() {
            Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "officeimo-studio-workflows-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose() {
            try {
                Directory.Delete(Path, recursive: true);
            } catch (IOException) {
                // Best effort for transient package handles on Windows.
            } catch (UnauthorizedAccessException) {
                // Best effort for transient package handles on Windows.
            }
        }
    }
}
