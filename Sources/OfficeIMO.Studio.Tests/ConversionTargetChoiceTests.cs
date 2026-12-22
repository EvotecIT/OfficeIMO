using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.VisualTree;
using OfficeIMO.Studio.Features.Shell;
using OfficeIMO.Studio.Features.Workflows;
using OfficeIMO.Studio.Infrastructure.Preferences;
using OfficeIMO.Word;

namespace OfficeIMO.Studio.Tests;

public sealed class ConversionTargetChoiceTests {
    [Fact]
    public void TheFormatCanChangeForOneFileOrForAllOfThem() {
        using var queue = new ConversionWorkbenchViewModel(_ => Task.FromResult<IReadOnlyList<string>>([]), _ => Task.FromResult<string?>(null));
        string root = Path.GetTempPath();
        Assert.True(queue.AddDroppedPaths([Path.Combine(root, "one.docx"), Path.Combine(root, "two.docx"), Path.Combine(root, "page.html")]));
        Assert.All(queue.Jobs, job => Assert.Equal(".pdf", job.Route.Route.TargetExtension));
        Assert.Equal(".pdf", queue.SharedTarget?.Route.TargetExtension);

        ConversionJobViewModel word = queue.Jobs[0];
        word.Route = word.Targets.Single(choice => choice.Route.TargetExtension == ".epub");
        Assert.Equal("docx-epub", word.Route.Route.Id);
        Assert.Null(queue.SharedTarget);
        // Every file in the list can become what is offered for all of them.
        Assert.All(queue.SharedTargets, shared => Assert.All(queue.Jobs, job =>
            Assert.Contains(job.Targets, choice => choice.Route.TargetExtension == shared.Route.TargetExtension)));

        queue.SharedTarget = queue.SharedTargets.Single(choice => choice.Route.TargetExtension == ".pdf");
        Assert.All(queue.Jobs, job => Assert.Equal(".pdf", job.Route.Route.TargetExtension));
    }

    [Fact]
    public void AFileThatCannotBeOpenedIsNotReportedAsAlreadyListed() {
        if (OperatingSystem.IsWindows()) return; // Creating symbolic links needs extra rights there.
        string root = Directory.CreateTempSubdirectory("officeimo-convert-").FullName;
        try {
            string first = Path.Combine(root, "one.docx"), second = Path.Combine(root, "two.docx");
            File.CreateSymbolicLink(first, second);
            File.CreateSymbolicLink(second, first);
            using var queue = new ConversionWorkbenchViewModel(_ => Task.FromResult<IReadOnlyList<string>>([]), _ => Task.FromResult<string?>(null));
            queue.AddDroppedPaths([first]);
            Assert.Empty(queue.Jobs);
            Assert.StartsWith("Couldn’t open: one.docx.", queue.Status);
            // A file waiting for its format doesn't hide the one that can't be opened.
            queue.AddDroppedPaths([first, Path.Combine(root, "report.pdf")]);
            Assert.True(queue.HasUnmatchedInputs);
            Assert.StartsWith(queue.UnmatchedInputMessage, queue.Status);
            Assert.Contains("one.docx", queue.Status);
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Theory]
    [InlineData(700, false)]
    [InlineData(1000, true)]
    [InlineData(1500, false)]
    public async Task AProtectedDocumentAsksForItsPasswordAndConverts(int width, bool dark) {
        using var app = TestAppBuilder.StartSession();
        await app.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            services.Preferences.Update(current => current with { Theme = dark ? StudioThemePreference.Dark : StudioThemePreference.Light });
            Directory.CreateDirectory(services.Paths.Root);
            string open = Path.Combine(services.Paths.Root, "Meeting notes.html"), locked = Path.Combine(services.Paths.Root, "Contract.docx");
            File.WriteAllText(open, "<p>Notes</p>");
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Protected text");
                document.Save(locked, new WordSaveOptions { Password = "open sesame" });
            }
            using var model = new MainWindowViewModel(_ => Task.FromResult<string?>(null), services: services);
            var queue = model.ConversionWorkbench;
            var view = new ConversionWorkbenchView { DataContext = model };
            var window = new Window { Width = width, Height = 760, Content = view };
            try {
                window.Show();
                Capture(window, $"convert-empty-{width}");
                Assert.True(queue.AddDroppedPaths([locked, open]));
                Capture(window, $"convert-files-{width}");
                await queue.RunQueueCommand.ExecuteAsync(null);
                ConversionJobViewModel job = queue.Jobs[0];
                Assert.Equal(ConversionJobState.Completed, queue.Jobs[1].State);
                Assert.True(job.NeedsPassword);
                Assert.False(queue.RunQueueCommand.CanExecute(null));
                window.UpdateLayout();
                Assert.True(queue.AddFilesCommand.CanExecute(null));
                TextBox password = Assert.Single(view.GetVisualDescendants().OfType<TextBox>(), box => box.Classes.Contains("password") && box.IsEffectivelyVisible);
                Assert.True(password.IsEffectivelyEnabled);
                Assert.Empty(job.Notices); // The library's own wording stays under the details.
                Capture(window, $"convert-password-{width}");
                password.Text = "wrong";
                Assert.Equal("wrong", job.Password);
                await queue.RunQueueCommand.ExecuteAsync(null);
                Assert.True(job.NeedsPassword);
                job.Password = "open sesame";
                Assert.True(queue.RunQueueCommand.CanExecute(null));
                await queue.RunQueueCommand.ExecuteAsync(null);
                Assert.Equal(ConversionJobState.Completed, job.State);
                Assert.True(File.Exists(job.OutputPath));
                Capture(window, $"convert-done-{width}");
            } finally { window.Close(); }
            return true;
        }, CancellationToken.None);
    }

    private static void Capture(Window window, string name) {
        window.UpdateLayout();
        using var frame = window.CaptureRenderedFrame();
        Assert.NotNull(frame);
        string? output = Environment.GetEnvironmentVariable("OFFICEIMO_STUDIO_VISUAL_OUTPUT");
        if (string.IsNullOrWhiteSpace(output)) return;
        Directory.CreateDirectory(output);
        frame.Save(Path.Combine(output, name + ".png"), Avalonia.Media.Imaging.PngBitmapEncoderOptions.Default);
    }
}
