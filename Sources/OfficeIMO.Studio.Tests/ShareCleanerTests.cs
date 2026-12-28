using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Styling;
using Avalonia.VisualTree;
using OfficeIMO.Studio.Features.Sharing;
using OfficeIMO.Studio.Features.Shell;
using OfficeIMO.Studio.Features.Workflows;
using OfficeIMO.Studio.Infrastructure;
using OfficeIMO.Word;

namespace OfficeIMO.Studio.Tests;

public sealed class ShareCleanerTests {
    [Theory]
    [InlineData(1200, 780, false)]
    [InlineData(390, 640, true)]
    public async Task ChosenDataLeavesTheCopyAndTheOriginalStays(int width, int height, bool dark) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            foreach (string id in StudioShareSnapshot.CategoryIds) {
                foreach (string part in new[] { ".Title", ".Detail" }) {
                    string key = "Share.Kind." + id + part;
                    Assert.NotEqual(key, services.Localizer.Get(key));
                }
            }
            string root = Directory.CreateDirectory(Path.Combine(services.Paths.Root, "share")).FullName;
            string source = Path.Combine(root, "Letter.docx");
            string target = Path.Combine(root, "Letter (clean).docx");
            using (WordDocument document = WordDocument.Create(source)) {
                document.Properties.Author = "Alex Morgan";
                document.AddParagraph("Dear customer").AddComment("Check the price first", "Alex Morgan", "AM");
                document.AddParagraph("Total").AddBookmark("Total");
                document.Save();
            }
            byte[] original = File.ReadAllBytes(source);
            var dialogs = new Dialogs(source, source);
            var window = new MainWindow(services, dialogs) { Width = width, Height = height, RequestedThemeVariant = dark ? ThemeVariant.Dark : ThemeVariant.Light };
            try {
                window.Show();
                window.ApplyResponsiveLayout(width);
                window.ViewModel.Commands["CleanForSharing"].Execute(null);
                Assert.True(window.ViewModel.IsShareCleanerMode);
                ShareCleanerViewModel model = window.ViewModel.ShareCleaner;
                Capture("empty");
                Assert.False(model.SaveCopyCommand.CanExecute(null));
                await model.OpenCommand.ExecuteAsync(null);
                Assert.True(model.Loaded, model.Details);
                Capture("review");
                var panel = window.GetVisualDescendants().OfType<ShareCleanerView>().Single(static view => view.IsEffectivelyVisible);
                CheckBox properties = panel.GetVisualDescendants().OfType<CheckBox>().Single(box => box.DataContext is ShareCleanerItem { Id: "properties" });
                Assert.True(properties.IsChecked);
                Assert.True(properties.Bounds.Width <= panel.Bounds.Width);

                properties.IsChecked = false;
                await model.SaveCopyCommand.ExecuteAsync(null);
                Assert.Equal(services.Localizer.Get("Project.Protected"), model.Details);
                Assert.Equal(original, File.ReadAllBytes(source));

                dialogs.Save = target;
                await model.SaveCopyCommand.ExecuteAsync(null);
                Assert.True(File.Exists(target), model.Details);
                Capture("saved");
                Assert.Equal(original, File.ReadAllBytes(source));
                using WordDocument copy = WordDocument.Load(target);
                Assert.Empty(copy.Comments);
                Assert.Equal("Alex Morgan", copy.Properties.Author);
                Assert.Contains(copy.Paragraphs, static paragraph => paragraph.Text == "Dear customer");

                foreach (ShareCleanerItem item in model.Usual.Concat(model.Others)) item.IsSelected = false;
                Assert.False(model.SaveCopyCommand.CanExecute(null));
            } finally { window.Close(); }
            return true;

            void Capture(string state) {
                window.UpdateLayout();
                using var frame = window.CaptureRenderedFrame();
                Assert.NotNull(frame);
                string? output = Environment.GetEnvironmentVariable("OFFICEIMO_STUDIO_VISUAL_OUTPUT");
                if (string.IsNullOrWhiteSpace(output)) return;
                Directory.CreateDirectory(output);
                frame.Save(Path.Combine(output, $"share-{width}-{state}.png"), Avalonia.Media.Imaging.PngBitmapEncoderOptions.Default);
            }
        }, CancellationToken.None);
    }

    private sealed class Dialogs(string input, string output) : IStudioFileDialogs {
        internal string Save = output;
        public Task<string?> PickOpenFileAsync(string title, StudioFileType type, CancellationToken token) => Task.FromResult<string?>(input);
        public Task<string?> PickSaveFileAsync(string title, string suggestedName, StudioFileType type, CancellationToken token) => Task.FromResult<string?>(Save);
        public Task<string?> PickFolderAsync(string title, CancellationToken token) => Task.FromResult<string?>(null);
    }
}
