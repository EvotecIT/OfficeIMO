using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using OfficeIMO.Access;
using OfficeIMO.Studio.Features.Shell;
using OfficeIMO.Studio.Features.Workflows;
using OfficeIMO.Studio.Infrastructure.Preferences;

namespace OfficeIMO.Studio.Tests;

public sealed class StudioAccessConversionTests {
    [Fact]
    public async Task EmptyCatalogConvertsWhileProtectedInputReportsWhyNoFileWasWritten() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            Directory.CreateDirectory(services.Paths.Root);
            string source = Path.Combine(services.Paths.Root, "Empty.accdb");
            string blocked = Path.Combine(services.Paths.Root, "Protected.accdb");
            using (var document = AccessDocument.Create()) document.Save(source);
            File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Access", "password-ace.accdb"), blocked);
            var original = File.ReadAllBytes(blocked);
            using var model = new MainWindowViewModel(_ => Task.FromResult<string?>(null), services: services);
            var queue = model.ConversionWorkbench;
            queue.SelectedRoute = queue.Routes.Single(choice => choice.Route.Id == "accdb-mdb");
            Assert.False(queue.HasJobs);
            Assert.False(queue.RunQueueCommand.CanExecute(null));
            Assert.True(queue.AddDroppedPaths([blocked, source]));
            var view = new ConversionWorkbenchView { DataContext = model };
            var window = new Window { Width = 1180, Height = 760, Content = view };
            try {
                window.Show();
                await queue.RunQueueCommand.ExecuteAsync(null);
                var failure = Assert.Single(queue.Jobs, candidate => candidate.State == ConversionJobState.Failed);
                Assert.Null(failure.OutputPath);
                Assert.False(File.Exists(Path.ChangeExtension(blocked, ".mdb")));
                Assert.Equal(original, File.ReadAllBytes(blocked));
                Assert.Contains(failure.ConversionEvidence!.Diagnostics, d => d.Code == "access.conversion.blocked.protection");
                var job = Assert.Single(queue.Jobs, candidate => candidate.State == ConversionJobState.Completed);
                using var output = AccessDocument.Load(job.OutputPath!);
                Assert.Equal(AccessFormatProfile.Jet4, output.Profile);
                Assert.Empty(output.Tables);
                queue.SelectedJob = failure;
                Capture(window, "protected-accdb");
                return true;
            } finally { window.Close(); }
        }, CancellationToken.None);
    }

    [Theory]
    [InlineData("mdb-accdb", AccessFileFormat.Mdb, AccessFormatProfile.Ace12, 840)]
    [InlineData("accdb-mdb", AccessFileFormat.Accdb, AccessFormatProfile.Jet4, 1280)]
    public async Task WorkbenchReopensConvertedTablesAndRefusesLockedFiles(string route,
        AccessFileFormat format, AccessFormatProfile target, int width) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            services.Preferences.Update(current => current with {
                Theme = width > 1000 ? StudioThemePreference.Dark : StudioThemePreference.Light
            });
            Directory.CreateDirectory(services.Paths.Root);
            string extension = format == AccessFileFormat.Mdb ? ".mdb" : ".accdb";
            string source = Path.Combine(services.Paths.Root, "Customers" + extension);
            string locked = Path.Combine(services.Paths.Root, "Open database" + extension);
            using (var document = AccessDocument.Create(new AccessCreateOptions { Format = format })) {
                var table = document.Tables.Add("Customers");
                table.Columns.Add("City", AccessDataType.ShortText);
                table.AppendRow(new AccessRowValues { ["City"] = "Gdańsk" });
                document.Save(source);
            }
            File.Copy(source, locked);
            File.WriteAllText(Path.ChangeExtension(locked, extension == ".mdb" ? ".ldb" : ".laccdb"), "open");
            using var model = new MainWindowViewModel(_ => Task.FromResult<string?>(null), services: services);
            var queue = model.ConversionWorkbench;
            queue.SelectedRoute = queue.Routes.Single(choice => choice.Route.Id == route);
            Assert.True(queue.AddDroppedPaths([source, locked]));
            var view = new ConversionWorkbenchView { DataContext = model };
            var window = new Window { Width = width, Height = width > 1000 ? 800 : 600, Content = view };
            try {
                window.Show();
                window.UpdateLayout();
                await queue.RunQueueCommand.ExecuteAsync(null);
                Assert.Equal(2, queue.Jobs.Count);
                var job = Assert.Single(queue.Jobs, candidate => candidate.State == ConversionJobState.Completed);
                Assert.Equal(route, job.Route.Route.Id);
                Assert.Equal(Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(source))),
                    job.SourceFingerprint, ignoreCase: true);
                Assert.NotNull(job.ConversionEvidence);
                using var output = AccessDocument.Load(job.OutputPath!);
                Assert.Equal(target, output.Profile);
                using var rows = output.Tables["Customers"].OpenDataReader();
                Assert.True(rows.Read());
                Assert.Equal("Gdańsk", rows.GetString(0));
                var failure = Assert.Single(queue.Jobs, candidate => candidate.State == ConversionJobState.Failed);
                Assert.Null(failure.OutputPath);
                Assert.Equal(File.ReadAllBytes(source), File.ReadAllBytes(locked));
                Capture(window, route);
                return true;
            } finally { window.Close(); }
        }, CancellationToken.None);
    }

    private static void Capture(Window window, string route) {
        window.UpdateLayout();
        using var frame = window.CaptureRenderedFrame();
        Assert.NotNull(frame);
        string? directory = Environment.GetEnvironmentVariable("OFFICEIMO_STUDIO_VISUAL_OUTPUT");
        if (!string.IsNullOrEmpty(directory)) {
            Directory.CreateDirectory(directory);
            frame.Save(Path.Combine(directory, route + ".png"), Avalonia.Media.Imaging.PngBitmapEncoderOptions.Default);
        }
    }
}
