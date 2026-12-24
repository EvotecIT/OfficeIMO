using Avalonia;
using Avalonia.Automation.Peers;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.VisualTree;
using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Reader;
using OfficeIMO.Studio.Features.Shell;
using OfficeIMO.Studio.Features.Workspace;
using OfficeIMO.Studio.Infrastructure.Preferences;

namespace OfficeIMO.Studio.Tests;

public sealed class StudioRestrictedViewingTests {
    [Fact]
    public async Task AccessibilitySearchRetainsMultipleMatchesPerPageAndHonorsCancellation() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            Directory.CreateDirectory(services.Paths.Root);
            string source = Path.Combine(services.Paths.Root, "multipage-restricted.pdf");
            PdfDocument.Create(document => {
                for (int i = 0; i < 60; i++) document.Page(page => page.Content(content => content.Paragraph("Needle and needle")));
            }, new PdfCreateOptions().Encryption(new PdfStandardEncryptionOptions("reader") {
                OwnerPassword = "owner", AllowedPermissions = PdfStandardPermissions.Accessibility
            })).Save(source);
            using var workspace = await PdfWorkspace.OpenAsync(source, default, services.Recovery, "reader");
            var reader = PdfDocumentSession.FromWorkspace(workspace);
            var hits = await reader.SearchAsync("needle", default);
            Assert.Equal(Enumerable.Range(1, 60).SelectMany(page => new[] { page, page }), hits.Select(hit => hit.PageNumber));
            Assert.Empty(await reader.SearchAsync("missing", default));
            using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => reader.SearchAsync("needle", cancelled.Token));
            using var cancellation = new CancellationTokenSource();
            var progress = new CancelSearchProgress(cancellation);
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => reader.SearchAsync("needle", cancellation.Token, progress));
            Assert.Equal(1, progress.Reports);
            return true;
        }, CancellationToken.None);
    }

    private sealed class CancelSearchProgress(CancellationTokenSource cancellation) : IProgress<double> {
        public int Reports { get; private set; }
        public void Report(double value) { Reports++; cancellation.Cancel(); }
    }

    [Theory]
    [InlineData(960, 620, false, PdfStandardPermissions.None)]
    [InlineData(1280, 800, true, PdfStandardPermissions.Accessibility)]
    public async Task PasswordDialogOpensRestrictedPagesInTheRealDocumentTab(int width, int height, bool dark, PdfStandardPermissions permissions) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            services.Preferences.Update(current => current with { Theme = dark ? StudioThemePreference.Dark : StudioThemePreference.Light });
            Directory.CreateDirectory(services.Paths.Root);
            string source = Path.Combine(services.Paths.Root, "Restricted document.pdf");
            PdfDocument.Create(document => {
                document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(500)).Content(content => content.Paragraph("Visible protected document")));
                document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(500)).Content(content => content.Paragraph("Second protected page")));
            }, new PdfCreateOptions().Encryption(new PdfStandardEncryptionOptions("reader") {
                OwnerPassword = "owner", AllowedPermissions = permissions
            })).Save(source);
            var window = new MainWindow(services) { Width = width, Height = height };
            try {
                window.Show();
                Task opening = window.TabHost.OpenDocumentAsync(source);
                foreach (string password in new[] { "incorrect", "reader" }) {
                    DateTime deadline = DateTime.UtcNow.AddSeconds(10);
                    while (!window.OwnedWindows.OfType<PdfPasswordDialog>().Any() && !opening.IsCompleted && DateTime.UtcNow < deadline) await Task.Delay(10);
                    var dialog = Assert.Single(window.OwnedWindows.OfType<PdfPasswordDialog>());
                    dialog.UpdateLayout();
                    Assert.Single(dialog.GetVisualDescendants().OfType<TextBox>()).Text = password;
                    var open = dialog.GetVisualDescendants().OfType<Button>().Single(button => Equals(button.Content, services.Localizer.Get("Common.Open")));
                    open.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                }
                await opening;
                var model = window.ViewModel;
                Assert.Null(model.ErrorMessage); Assert.Equal(2, model.Pages.Count);
                Assert.Equal(permissions != PdfStandardPermissions.None, model.SearchCommand.CanExecute(null));
                Assert.False(model.CanExtractPages);
                foreach (var page in model.Pages) {
                    page.AttachToViewport(); await page.EnsureRenderedAsync();
                    // The viewport can replace this load when its first layout changes the fitted zoom.
                    using var renderTimeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
                    while (page.IsRendering) await Task.Delay(10, renderTimeout.Token);
                    Assert.Null(page.RenderError); Assert.NotNull(page.PageImage);
                    Assert.NotNull(page.Scene);
                    Assert.NotNull(page.Scene.Interactions);
                    Assert.Empty(page.Scene.Interactions.TextRegions);
                    Assert.Empty(page.Scene.Interactions.Regions);
                }
                model.ZoomInCommand.Execute(null);
                model.NextPageCommand.Execute(null);
                model.FitPageCommand.Execute(null);
                foreach (var page in model.Pages) {
                    await page.EnsureRenderedAsync(); Assert.Null(page.RenderError);
                }
                window.UpdateLayout(); await Task.Delay(80); window.UpdateLayout();
                Assert.False(string.IsNullOrWhiteSpace(model.SecurityWarning));
                Assert.Contains(window.GetVisualDescendants().OfType<TextBlock>(), text => text.IsEffectivelyVisible && text.Text == model.SecurityWarning);
                // The restriction is already reported; reading needs no way back, and the reader can dismiss it.
                Assert.False(model.CanReturnToReading);
                model.DismissSecurityWarningCommand.Execute(null);
                Assert.False(model.HasSecurityWarning);
                // Screen readers get the page text only when the document allows them; copying stays blocked and says why.
                // Page thumbnails are canvases too, and focusing a page can scroll the pane, which recycles page controls.
                Features.Reader.PdfPageCanvas canvas = null!;
                await TextEditingReviewTests.WaitUntilAsync(() => {
                    window.UpdateLayout();
                    canvas = window.GetVisualDescendants().OfType<Features.Reader.PdfPageCanvas>().FirstOrDefault(item =>
                        item.Name == "PageCanvas" && item.IsEffectivelyVisible && item.Scene?.PageNumber == model.SelectedPage!.PageNumber)!;
                    if (canvas is { IsFocused: true }) return true;
                    canvas?.Focus();
                    return false;
                });
                bool readable = permissions.HasFlag(PdfStandardPermissions.Accessibility);
                Assert.Equal(readable, ControlAutomationPeer.CreatePeerForElement(canvas).GetChildren()
                    .Any(peer => peer.GetName().Contains("protected", StringComparison.Ordinal)));
                string denied = services.Localizer.Get("Capability.CopyingDenied");
                canvas.SelectAllPageText();
                Assert.False(canvas.HasTextSelection);
                window.KeyPress(Key.C, RawInputModifiers.Control, PhysicalKey.C, "c");
                Assert.Equal(denied, model.ErrorMessage);
                Assert.True(model.HasVisibleError);
                // A second attempt from another task moves the notice there.
                StudioDocumentMode reading = model.DocumentMode;
                model.DocumentMode = StudioDocumentMode.Annotate;
                Assert.False(model.HasVisibleError);
                await model.ExportDocumentCommand.ExecuteAsync("Text");
                Assert.True(model.HasVisibleError);
                // While a task from another mode runs, the notice still appears where Copy is pressed.
                model.IsWorkspaceBusy = true;
                model.DocumentMode = reading;
                canvas.RaiseEvent(new KeyEventArgs { RoutedEvent = InputElement.KeyDownEvent, Key = Key.C, KeyModifiers = KeyModifiers.Control });
                Assert.True(model.HasVisibleError);
                model.IsWorkspaceBusy = false;
                foreach (string kind in new[] { "Text", "Markdown", "Json", "Images" }) {
                    model.ErrorMessage = null;
                    await model.ExportDocumentCommand.ExecuteAsync(kind);
                    Assert.Equal(denied, model.ErrorMessage);
                }
                model.ErrorMessage = null;
                window.FindControl<DocumentWorkspaceView>("DocumentWorkspace")!.FocusSearch();
                model.SearchQuery = "Visible";
                if (model.CanSearchDocument) {
                    await model.SearchCommand.ExecuteAsync(null);
                    Assert.Single(model.SearchResults);
                    Assert.Single(model.Pages[0].SearchHighlights);
                    Assert.NotNull(model.Pages[0].ActiveSearchHighlight);
                    model.Pages[0].AttachToViewport(); await model.Pages[0].EnsureRenderedAsync();
                    Assert.NotNull(model.Pages[0].Scene);
                    Assert.NotNull(model.Pages[0].Scene!.Interactions);
                    Assert.Empty(model.Pages[0].Scene!.Interactions!.TextRegions);
                    Assert.Empty(model.Pages[0].Scene!.Interactions!.Regions);
                } else {
                    Assert.Empty(model.SearchResults);
                    Assert.Equal(services.Localizer.Get("Capability.SearchRestricted"), model.SearchPosition);
                }
                window.UpdateLayout(); await Task.Delay(80); window.UpdateLayout();
                string? root = Environment.GetEnvironmentVariable("OFFICEIMO_STUDIO_RESTRICTED_CAPTURE_DIR");
                if (!string.IsNullOrEmpty(root)) {
                    Directory.CreateDirectory(root); using var frame = window.CaptureRenderedFrame(); Assert.NotNull(frame);
                    frame.Save(Path.Combine(root, $"restricted-{width}-{dark}.png"), Avalonia.Media.Imaging.PngBitmapEncoderOptions.Default);
                }
            } finally { foreach (var dialog in window.OwnedWindows.ToArray()) dialog.Close(); window.Close(); window.TabHost.Dispose(); }
            return true;
        }, CancellationToken.None);
    }

    [Theory]
    [InlineData(PdfStandardPermissions.None)]
    [InlineData(PdfStandardPermissions.Accessibility)]
    [InlineData(PdfStandardPermissions.CopyContents)]
    public async Task UserPasswordViewingKeepsLogicalContentAndSearchPermissionBound(PdfStandardPermissions permissions) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            Directory.CreateDirectory(services.Paths.Root);
            string source = Path.Combine(services.Paths.Root, "restricted.pdf");
            PdfDocument.Create(document => document.Page(page => page.Content(content => content.Paragraph("Visible protected document"))), new PdfCreateOptions().Encryption(new PdfStandardEncryptionOptions("reader") {
                OwnerPassword = "owner", AllowedPermissions = permissions
            })).Save(source);
            byte[] original = File.ReadAllBytes(source);
            using var workspace = await PdfWorkspace.OpenAsync(source, default, services.Recovery, "reader");
            bool contentAllowed = permissions.HasFlag(PdfStandardPermissions.CopyContents);
            Assert.Equal(contentAllowed, workspace.ViewInfo.CanExtractContent);
            Assert.Equal(contentAllowed, workspace.DocumentInfo is not null);
            var reader = PdfDocumentSession.FromWorkspace(workspace);
            var scene = await reader.LoadPageSceneAsync(1, default);
            Assert.NotNull(scene.Interactions);
            Assert.Equal(contentAllowed, scene.Interactions.TextRegions.Count > 0);
            if (!contentAllowed) {
                Assert.Empty(scene.Interactions.Regions);
                Assert.True(scene.RequiresRasterFallback);
                Assert.Empty(scene.Drawing.Elements);
            }
            string text = Path.Combine(services.Paths.Root, "export.txt");
            if (contentAllowed) Assert.Equal(1, await workspace.ExportDocumentAsync(PdfExportKind.Text, text, default));
            else {
                var denial = await Assert.ThrowsAsync<PdfPermissionDeniedException>(() => workspace.ExportDocumentAsync(PdfExportKind.Text, text, default));
                Assert.Equal(services.Localizer.Get("Capability.CopyingDenied"), Infrastructure.StudioMessages.Describe(denial));
                Assert.False(File.Exists(text));
            }
            var rendered = await reader.RenderPageAsync(1, 1, default);
            Assert.NotNull(rendered);
            if (permissions == PdfStandardPermissions.None)
                await Assert.ThrowsAsync<InvalidOperationException>(() => reader.SearchAsync("Visible", default));
            else Assert.Single(await reader.SearchAsync("Visible", default));
            Assert.False(workspace.CanExtractPages); Assert.False(workspace.CanChangeEncryption("reader"));
            Assert.True(workspace.CanChangeEncryption("owner"));
            Assert.Equal(original, File.ReadAllBytes(source)); Assert.False(workspace.IsDirty);
            return true;
        }, CancellationToken.None);
    }
}
