using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Styling;
using Avalonia.VisualTree;
using OfficeIMO.Project;
using OfficeIMO.Studio.Features.Shell;
using OfficeIMO.Studio.Features.Workflows;
using OfficeIMO.Studio.Infrastructure;

namespace OfficeIMO.Studio.Tests;

public sealed class ProjectWorkbenchTests {
    [Fact]
    public async Task CancelledProviderReadKeepsPendingRenameAndPublishesOnlyToALocalCopy() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            using var plan = ProjectDocument.Create();
            plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
            plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            var task = plan.Tasks.Add("Prepare");
            task.Duration = ProjectDuration.WorkingDays(1);
            plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
            using var bytes = new MemoryStream();
            plan.Save(bytes, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
            var file = new TestStorageFile("content://officeimo/schedules/input", bytes.ToArray(), "Schedule.mpp");
            string source = await services.Storage.RegisterAsync(file.Item, default);
            var target = new TestStorageFile("content://officeimo/schedules/output", [1, 2, 3], "Existing.mpp");
            var dialogs = new Dialogs(source, await services.Storage.RegisterAsync(target.Item, default));
            using var model = new ProjectWorkbenchViewModel(() => dialogs, services.Storage, new Guard { Allowed = true }, services.Localizer);
            await model.OpenCommand.ExecuteAsync(null);
            Assert.True(model.Loaded, model.Diagnostics);
            model.NewName = "Check – Łódź";
            file.BeforeRead = () => model.CancelCommand.Execute(null);
            await model.OpenCommand.ExecuteAsync(null);
            Assert.True(model.ConfirmOpen);
            await model.DiscardAndOpenCommand.ExecuteAsync(null);
            Assert.Equal(2, file.Reads);
            Assert.Equal(file.Reads, file.ClosedReads);
            Assert.False(model.IsBusy);
            Assert.Equal("Check – Łódź", model.NewName);
            Assert.Equal("Prepare", model.Selected!.Name);
            await model.SaveCopyCommand.ExecuteAsync(null);
            Assert.Equal(services.Localizer.Get("Project.LocalCopy"), model.Diagnostics);
            Assert.Equal(0, target.Writes);
            Assert.Equal(new byte[] { 1, 2, 3 }, target.Bytes);
            dialogs.Save = Path.Combine(Directory.CreateDirectory(services.Paths.Root).FullName, "Copy.mpp");
            await model.SaveCopyCommand.ExecuteAsync(null);
            Assert.True(File.Exists(dialogs.Save), model.Diagnostics);
            using var saved = ProjectDocument.Load(dialogs.Save);
            Assert.Equal("Check – Łódź", saved.Tasks.GetByUid(task.Uid).Name);
            Assert.Equal(0, file.Writes);
            Assert.Equal(bytes.ToArray(), file.Bytes);
            return true;
        }, CancellationToken.None);
    }

    [Theory]
    [InlineData(1200, 780, false)]
    [InlineData(800, 600, true)]
    [InlineData(390, 480, false)]
    public async Task RenameThroughTheWorkspacePreservesSourceAndReopensTheSelectedRow(int width, int height, bool dark) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            string root = Directory.CreateDirectory(Path.Combine(services.Paths.Root, "schedules")).FullName;
            string source = Path.Combine(root, "Delivery.mpp");
            string target = Path.Combine(root, "Delivery-review.mpp");
            using var plan = ProjectDocument.Create();
            plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
            plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            var team = plan.Resources.AddWork("Delivery lead");
            foreach (string label in new[] { "Design", "Build", "Review", "Quality review", "Release", "Confirm installation with the regional operations and service teams" }) {
                var task = plan.Tasks.Add(label);
                task.Duration = ProjectDuration.WorkingDays(2);
                plan.Assignments.Add(task, team, ProjectUnits.Percent(100));
            }
            plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
            plan.Save(source);
            var original = File.ReadAllBytes(source);
            var dialogs = new Dialogs(source, source);
            var window = new MainWindow(services, dialogs) { Width = width, Height = height, RequestedThemeVariant = dark ? ThemeVariant.Dark : ThemeVariant.Light };
            try {
                window.Show();
                window.ApplyResponsiveLayout(width);
                window.ViewModel.Commands["Project"].Execute(null);
                Assert.True(window.ViewModel.IsProjectMode);
                var model = window.ViewModel.ProjectWorkbench;
                Capture("empty");
                var panel = window.GetVisualDescendants().OfType<ProjectWorkbenchView>().Single(v => v.IsEffectivelyVisible);
                var open = panel.GetVisualDescendants().OfType<Button>().Single(b => b.Command == model.OpenCommand);
                Assert.True(open.IsEffectivelyEnabled);
                open.Command!.Execute(null);
                await model.OpenCommand.ExecutionTask!;
                Assert.True(model.Loaded, model.Diagnostics);
                Assert.Equal(6, model.Rows.Count);
                Assert.False(window.TabHost.CanPublishPath(source));
                Assert.False(window.TabHost.CanPublishDirectory(root));
                model.Filter = "Review";
                Assert.Equal(2, model.Rows.Count);
                model.Selected = model.Rows.Last();
                int uid = model.Selected.Uid;
                model.NewName = "Quality review – Łódź";
                model.Filter = "Design";
                Assert.Equal("Design", Assert.Single(model.Rows).Name);
                Assert.False(model.SaveCopyCommand.CanExecute(null));
                model.Filter = "Missing task";
                await model.OpenCommand.ExecuteAsync(null);
                Assert.True(model.ConfirmOpen);
                model.KeepEditingCommand.Execute(null);
                model.Filter = "Rev";
                model.Filter = "Review";
                Assert.Equal(uid, model.Selected!.Uid);
                Assert.Equal("Quality review – Łódź", model.NewName);
                Assert.True(model.SaveCopyCommand.CanExecute(null));
                Capture("selected");
                await model.OpenCommand.ExecuteAsync(null);
                Assert.True(model.ConfirmOpen);
                Capture("confirm");
                model.KeepEditingCommand.Execute(null);
                Assert.False(model.ConfirmOpen);
                Assert.Equal("Quality review – Łódź", model.NewName);
                Assert.Equal(uid, model.Selected!.Uid);
                if (width == 390) {
                    var item = panel.GetVisualDescendants().OfType<TextBlock>().Single(t => t.IsEffectivelyVisible && t.Text == "Quality review");
                    Assert.True(item.Bounds.Width > 80);
                    var scroll = panel.GetVisualDescendants().OfType<ScrollViewer>().First();
                    scroll.ScrollToEnd();
                    Capture("rename");
                    var save = panel.GetVisualDescendants().OfType<Button>().Single(b => b.Command == model.SaveCopyCommand);
                    var at = save.TranslatePoint(default, panel);
                    Assert.True(at.HasValue && at.Value.Y >= 0 && at.Value.Y + save.Bounds.Height <= panel.Bounds.Height);
                }
                await model.SaveCopyCommand.ExecuteAsync(null);
                Assert.NotEmpty(model.Diagnostics);
                Assert.Equal(original, File.ReadAllBytes(source));
                Capture("protected");
                dialogs.Save = target;
                await model.SaveCopyCommand.ExecuteAsync(null);
                Assert.True(File.Exists(target), model.Diagnostics);
                Assert.Equal(original, File.ReadAllBytes(source));
                using var restored = ProjectDocument.Load(target);
                Assert.Equal("Quality review – Łódź", restored.Tasks.GetByUid(uid).Name);
                Assert.Equal(plan.Tasks.GetByUid(uid).Finish, restored.Tasks.GetByUid(uid).Finish);
                Assert.Equal("Review", restored.Tasks.GetByUid(uid - 1).Name);
                Assert.Equal(uid, model.Selected!.Uid);
                Assert.False(model.SaveCopyCommand.CanExecute(null));
                Capture("saved");
                Assert.False(window.TabHost.CanPublishPath(target));
                Assert.True(window.TabHost.CanPublishPath(source));
                model.Filter = "Missing task";
                Assert.True(model.NoMatches);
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
                frame.Save(Path.Combine(output, $"project-{width}-{state}.png"), Avalonia.Media.Imaging.PngBitmapEncoderOptions.Default);
            }
        }, CancellationToken.None);
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp8, "mpp")]
    [InlineData(ProjectFileFormat.Mpp9, "mpp")]
    [InlineData(ProjectFileFormat.Mpp12, "mpp")]
    [InlineData(ProjectFileFormat.Mpt14, "mpt")]
    [InlineData(ProjectFileFormat.Xml, "xml")]
    [InlineData(ProjectFileFormat.Mpx4, "mpx")]
    public async Task CopyRequiresAnUnoccupiedDestinationAndRetainsGeneration(ProjectFileFormat format, string extension) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var services = ((App)Application.Current!).Services;
            string root = Directory.CreateDirectory(Path.Combine(services.Paths.Root, format.ToString())).FullName;
            string source = Path.Combine(root, "Original." + extension);
            string target = Path.Combine(root, "Copy." + extension);
            using var plan = ProjectDocument.Create();
            plan.Calendar = plan.Calendars.AddStandardWorkingWeek();
            plan.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            var task = plan.Tasks.Add("Install");
            task.Duration = ProjectDuration.WorkingDays(2);
            plan.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
            plan.Save(source, new ProjectSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });
            var original = File.ReadAllBytes(source);
            var dialogs = new Dialogs(source, target);
            var guard = new Guard();
            using var model = new ProjectWorkbenchViewModel(() => dialogs, services.Storage, guard, services.Localizer);
            await model.OpenCommand.ExecuteAsync(null);
            Assert.True(model.Loaded, model.Diagnostics);
            model.NewName = "Pending edit";
            await model.OpenCommand.ExecuteAsync(null);
            Assert.True(model.ConfirmOpen);
            model.KeepEditingCommand.Execute(null);
            Assert.False(model.ConfirmOpen);
            Assert.Equal("Pending edit", model.NewName);
            await model.OpenCommand.ExecuteAsync(null);
            await model.DiscardAndOpenCommand.ExecuteAsync(null);
            Assert.Equal("Install", model.NewName);
            Assert.False(model.SaveCopyCommand.CanExecute(null));
            model.NewName = "Commission";
            await model.SaveCopyCommand.ExecuteAsync(null);
            Assert.Contains(services.Localizer.Get("Project.Protected"), model.Diagnostics);
            Assert.False(File.Exists(target));
            guard.Allowed = true;
            if (format == ProjectFileFormat.Xml) {
                string wrong = Path.Combine(root, "Wrong.mpp");
                File.Copy(source, wrong);
                var mismatch = new Dialogs(wrong, Path.Combine(root, "Copy.mpp"));
                using var second = new ProjectWorkbenchViewModel(() => mismatch, services.Storage, guard, services.Localizer);
                await second.OpenCommand.ExecuteAsync(null);
                second.NewName = "Review";
                await second.SaveCopyCommand.ExecuteAsync(null);
                Assert.False(File.Exists(mismatch.Save));
                Assert.Equal(services.Localizer.Get("Project.Invalid"), second.Diagnostics);
            }
            if (format == ProjectFileFormat.Mpp9) {
                dialogs.Save = "content://officeimo/existing.mpp";
                Assert.True(services.Storage.UsesProviderPublication(dialogs.Save));
                await model.SaveCopyCommand.ExecuteAsync(null);
                Assert.Equal(services.Localizer.Get("Project.LocalCopy"), model.Diagnostics);
            }
            if (extension == "mpt") {
                dialogs.Save = Path.Combine(root, "Global.mpt");
                await model.SaveCopyCommand.ExecuteAsync(null);
                Assert.False(File.Exists(dialogs.Save));
            }
            dialogs.Save = Path.Combine(root, "Occupied." + extension);
            File.WriteAllText(dialogs.Save, "existing");
            await model.SaveCopyCommand.ExecuteAsync(null);
            Assert.Equal("existing", File.ReadAllText(dialogs.Save));
            dialogs.Save = target;
            await model.SaveCopyCommand.ExecuteAsync(null);
            Assert.True(File.Exists(target), model.Diagnostics);
            Assert.Equal(original, File.ReadAllBytes(source));
            using var copy = ProjectDocument.Load(target);
            Assert.Equal(format, copy.Inspect().DefaultSaveFormat);
            Assert.Equal("Commission", copy.Tasks.GetByUid(task.Uid).Name);
            return true;
        }, CancellationToken.None);
    }

    private sealed class Guard : IOfficePublicationGuard {
        internal bool Allowed;
        public Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken token) => Task.FromResult(Allowed);
    }

    private sealed class Dialogs(string input, string output) : IStudioFileDialogs {
        internal string Save = output;
        public Task<string?> PickOpenFileAsync(string title, StudioFileType type, CancellationToken token) => Task.FromResult<string?>(input);
        public Task<string?> PickSaveFileAsync(string title, string suggestedName, StudioFileType type, CancellationToken token) => Task.FromResult<string?>(Save);
        public Task<string?> PickFolderAsync(string title, CancellationToken token) => Task.FromResult<string?>(null);
    }
}
