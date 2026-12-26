using OfficeIMO.Pdf;
using OfficeIMO.Workflows.IWork;
using Xunit;

namespace OfficeIMO.Workflows.IWork.Tests;

public sealed partial class IWorkWorkflowTests {
    [Theory]
    [InlineData("pages", "pages-pdf", false)]
    [InlineData("pages", "pages-pdf", true)]
    [InlineData("numbers", "numbers-pdf", false)]
    [InlineData("numbers", "numbers-pdf", true)]
    [InlineData("key", "keynote-pdf", false)]
    [InlineData("key", "keynote-pdf", true)]
    public async Task Registered_pdf_encryption_is_rejected_before_capture_or_publication(string kind, string route, bool compress) {
        using var files = new Files(kind, "pdf");
        File.WriteAllText(files.Output, "keep existing");
        var settings = new IWorkWorkflowOptions();
        var pdf = new PdfCreateOptions().Encryption("synthetic-document-password");
        if (kind == "pages") settings.PagesPdfOptions.PdfOptions = pdf;
        else if (kind == "numbers") settings.NumbersPdfOptions.PdfOptions = pdf;
        else settings.KeynotePdfOptions.PdfOptions = pdf;
        // Copying the settings never checks them; the run rejects them at its validate stage.
        Assert.IsType<IWorkWorkflowOptions>(new OfficeConversionOptions { RouteOptions = settings }.Clone().RouteOptions);
        OfficeWorkflowRequest request = files.Request(route);
        request.RouteOptions = settings;
        request.ConversionOptions = new() { CompressPdfOutput = compress };
        request.FileConflict = OfficeFileConflictPolicy.Replace;
        var result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.False(result.Succeeded);
        Assert.Contains("encryption", result.Summary, StringComparison.OrdinalIgnoreCase);
        Assert.Equal("validate", Assert.Single(result.Diagnostics, diagnostic => diagnostic.Code == "WorkflowFailed").Details["stage"]);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "SourceSnapshot");
        Assert.Equal("keep existing", File.ReadAllText(files.Output));
        Assert.Empty(Directory.GetFiles(files.Root, "*.tmp"));
    }

    [Fact]
    public async Task Nested_settings_are_copied_unchecked_and_rejected_when_the_run_starts() {
        var settings = new IWorkWorkflowOptions();
        settings.ReadOptions.MaxTableRows = 0;
        settings.ConversionOptions.Mode = (OfficeIMO.IWork.IWorkConversionMode)99;
        Assert.Equal(0, settings.Clone().ReadOptions.MaxTableRows);
        new OfficeConversionOptions {
            PdfLoad = new PdfLoadOptions { Limits = new PdfReadLimits { MaxPages = 0 } },
            PlainTextPdf = new PdfTextImportOptions { TabSize = 0 },
            RouteOptions = new OfficeWorkflowRouteOptions {
                WebArticleEpub = new WebArticleEpubOptions { Web = { MaxConcurrentRequests = 0 } },
                MarkdownPowerPoint = new MarkdownPowerPointExportOptions { TitleHeadingLevel = 0 },
                PublisherRead = new OfficeIMO.Publisher.PublisherLoadOptions { MaxPages = 0 }
            }
        }.Clone();

        using var files = new Files("pages", "docx");
        OfficeWorkflowRequest request = files.Request("pages-docx");
        request.RouteOptions = settings;
        var result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.Equal("validate", Assert.Single(result.Diagnostics, diagnostic => diagnostic.Code == "WorkflowFailed").Details["stage"]);
    }
}
