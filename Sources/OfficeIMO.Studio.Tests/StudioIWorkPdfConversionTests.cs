using Avalonia;
using Avalonia.Controls;
using OfficeIMO.IWork;
using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Shell;
using OfficeIMO.Studio.Features.Workflows;
using OfficeIMO.Studio.Infrastructure.Preferences;

namespace OfficeIMO.Studio.Tests;

public sealed partial class StudioIWorkConversionTests {
    [Theory]
    [InlineData("simple.pages", "pages-pdf", 1, "hello pages", 840)]
    [InlineData("simple.pages", "pages-pdf", 1, "hello pages", 1280)]
    [InlineData("simple.numbers", "numbers-pdf", 1, "Z", 840)]
    [InlineData("simple.numbers", "numbers-pdf", 1, "Z", 1280)]
    [InlineData("complete.key", "keynote-pdf", 2, "hello keynote", 840)]
    [InlineData("complete.key", "keynote-pdf", 2, "hello keynote", 1280)]
    public async Task Explicit_PDF_choice_runs_complete_iwork_conversion_and_shows_shared_evidence(
        string fixture, string route, int pages, string text, int width) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            services.Preferences.Update(current => current with { Theme = width > 1000 ? StudioThemePreference.Dark : StudioThemePreference.Light });
            Directory.CreateDirectory(services.Paths.Root);
            string source = Path.Combine(services.Paths.Root, fixture);
            if (fixture == "complete.key") {
                IWorkKeynoteDocument keynote = IWorkKeynoteDocument.Create();
                keynote.AddSlide().AddText("hello keynote", OfficeLength.Points(40), OfficeLength.Points(40), OfficeLength.Points(600), OfficeLength.Points(180), fontSize: OfficeLength.Points(24));
                keynote.AddSlide().AddText("Second slide", OfficeLength.Points(40), OfficeLength.Points(40), OfficeLength.Points(600), OfficeLength.Points(180), fontSize: OfficeLength.Points(24));
                keynote.Save(source);
            } else {
                File.Copy(Fixture(fixture), source);
            }
            using var model = new MainWindowViewModel(_ => Task.FromResult<string?>(null), services: services);
            var queue = model.ConversionWorkbench;
            queue.SelectedRoute = queue.Routes.Single(choice => choice.Route.Id == route);
            Assert.True(queue.AddDroppedPaths([source]));
            ConversionJobViewModel job = Assert.Single(queue.Jobs);
            Assert.Equal(route, job.Route.Route.Id);
            Assert.False(job.SupportsIWorkOptions); // The PDF route enforces complete editable content.
            var view = new ConversionWorkbenchView { DataContext = model };
            var window = new Window { Width = width, Height = width > 1000 ? 800 : 600, Content = view };
            try {
                window.Show(); window.UpdateLayout();
                await queue.RunQueueCommand.ExecuteAsync(null);
                Assert.Equal(ConversionJobState.Completed, job.State);
                PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(File.ReadAllBytes(job.OutputPath!)));
                Assert.Equal(pages, pdf.Pages.Count);
                Assert.Contains(text, pdf.ExtractText());
                Assert.Equal("iwork-editable,pdf", job.ConversionEvidence!.Facts["conversionStages"]);
                Assert.Equal("False", job.ConversionEvidence.Facts["partialEditableReconstruction"]);
                Assert.Equal(64, job.SourceFingerprint.Length);
                Assert.Contains(job.Diagnostics, diagnostic => diagnostic.Code == "conversion-output-reopened");
                await queue.PreviewOutputCommand.ExecuteAsync(null);
                Assert.Equal(pages, queue.OutputPreviewPages.Count);
                view.FindControl<StackPanel>("ConversionEvidencePanel")!.BringIntoView(); window.UpdateLayout();
                Assert.True(view.FindControl<StackPanel>("ConversionEvidencePanel")!.IsEffectivelyVisible);
                Capture(window, route + "-" + width);
                return true;
            } finally { window.Close(); }
        }, CancellationToken.None);
    }

    [Fact]
    public async Task Default_Keynote_PDF_choice_rejects_omitted_speaker_notes() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            Directory.CreateDirectory(services.Paths.Root);
            string source = Path.Combine(services.Paths.Root, "simple.key");
            File.Copy(Fixture("simple.key"), source);
            byte[] original = File.ReadAllBytes(source);
            using var model = new MainWindowViewModel(_ => Task.FromResult<string?>(null), services: services);
            var queue = model.ConversionWorkbench;
            queue.SelectedRoute = queue.Routes.Single(choice => choice.Route.Id == "keynote-pdf");
            Assert.True(queue.AddDroppedPaths([source]));
            ConversionJobViewModel job = Assert.Single(queue.Jobs);
            await queue.RunQueueCommand.ExecuteAsync(null);
            Assert.Equal(ConversionJobState.Failed, job.State);
            Assert.Null(job.OutputPath);
            Assert.Equal(original, File.ReadAllBytes(source));
            Assert.Contains(job.ConversionEvidence!.Diagnostics, diagnostic =>
                diagnostic.Code == "speaker-notes-omitted" && diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.False(job.SupportsIWorkOptions);
            return true;
        }, CancellationToken.None);
    }
}
