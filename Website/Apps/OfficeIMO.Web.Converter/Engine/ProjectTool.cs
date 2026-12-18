using System.Globalization;
using System.IO.Compression;
using OfficeIMO.Drawing;
using System.Text;
using OfficeIMO.Project;
using OfficeIMO.Web.Converter.Models;

namespace OfficeIMO.Web.Converter.Engine;

internal static class ProjectTool {
    internal static bool SupportsOutput(string format) => format is "tasks" or "xml" or "mpp" or "gantt";

    internal static ToolResultDocument Run(ToolSession session, ToolOptions options) {
        session.ReplaceArtifacts();
        var input = session.Input();
        string uidText = options.Text("uid").Trim();
        string name = options.Text("name").Trim();
        bool edit = uidText.Length != 0 || name.Length != 0;
        string format = options.Text("output", "tasks");
        if (!SupportsOutput(format))
            return ToolResultDocument.Failure("Unknown format", "Choose a download format.");
        if (edit && format != "tasks")
            return ToolResultDocument.Failure("Choose one operation", "Clear the rename fields to export, or choose the task list to rename a task.");
        int uid = 0;
        if (edit && (!int.TryParse(uidText, NumberStyles.None, CultureInfo.InvariantCulture, out uid) || uid < 1 ||
                     name.Length is 0 or > 255 || name.Any(char.IsControl)))
            return ToolResultDocument.Failure("Check both fields", "Enter a positive task UID and a single-line name up to 255 characters, or leave both fields blank.");

        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.SourceName = input.Name;
        if (edit || format is "xml" or "mpp") limits.AccessMode = OfficeDocumentAccessMode.ReadWrite;
        using var buffer = new MemoryStream(input.Bytes, writable: false);
        using var project = ProjectDocument.Load(buffer, limits);
        var info = project.Inspect();
        var warnings = info.ReadDiagnostics.Select(d => new ToolItem(d.Code, d.Code, d.Message,
            d.Severity == OfficeDiagnosticSeverity.Information ? ToolState.Info : ToolState.Warning, "File details")).ToList();
        BrowserConversionArtifact? download = null;
        string title = "Schedule inspected";
        if (edit) {
            if (info.DefaultSaveFormat != ProjectFileFormat.Mpp14)
                return ToolResultDocument.Failure("This format cannot be renamed", "Use an MPP14 schedule to rename a task.");
            var task = project.AllTasks.SingleOrDefault(t => t.Uid == uid && t.IsNull != true);
            if (task == null) return ToolResultDocument.Failure("Task UID not found", "Choose a task UID from the task list.");
            task.Name = name;
            using var output = new MemoryStream();
            project.Save(output, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14, MaxOutputBytes = limits.MaxInputBytes });
            output.Position = 0;
            using var check = ProjectDocument.Load(output, ProjectLoadOptions.UntrustedDefaults);
            if (check.Tasks.GetByUid(uid).Name != name || check.Inspect().TaskCount != info.TaskCount)
                throw new InvalidDataException("The saved schedule did not retain the requested task change.");
            title = "Task renamed in a new copy";
            download = new BrowserConversionArtifact(output.ToArray(), "schedule-edited.mpp", "application/vnd.ms-project");
        } else if (format == "gantt") {
            var view = project.CreateView(new ProjectViewOptions { MaxRows = 1000, MaxBuckets = 260, MaxPages = 30 });
            foreach (var item in view.Report.Diagnostics)
                warnings.Add(new ToolItem(item.Code, item.Code, item.Message, ToolState.Warning, "Report"));
            download = ExportGantt(view);
            title = "Gantt report ready";
        } else if (format is "xml" or "mpp") {
            bool native = format == "mpp";
            if (native != (info.DefaultSaveFormat == ProjectFileFormat.Xml))
                return ToolResultDocument.Failure("Check the source format", native
                    ? "Use Project XML to create MPP14." : "Use MPP, MPT or MPX to export Project XML.");
            string code = options.Text("currency").Trim().ToUpperInvariant();
            if (!native && (code.Length > 0 || project.Settings.CurrencyCode == null)) {
                if (code.Length != 3 || !code.All(c => c is >= 'A' and <= 'Z'))
                    return ToolResultDocument.Failure("Currency required", "Enter a three-letter currency code for Project XML export.");
                if (project.Settings.CurrencyCode != null && !string.Equals(project.Settings.CurrencyCode, code, StringComparison.OrdinalIgnoreCase))
                    return ToolResultDocument.Failure("Check the currency", "The code conflicts with the schedule currency.");
                project.Settings.CurrencyCode ??= code;
            }
            var save = new ProjectSaveOptions {
                Format = native ? ProjectFileFormat.Mpp14 : ProjectFileFormat.Xml,
                LossPolicy = native ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report, MaxOutputBytes = limits.MaxInputBytes
            };
            var assessment = project.AssessSave(save);
            if (assessment.HasErrors || (native && (assessment.HasLoss || info.ReadDiagnostics.Any(d => d.LossKind != OfficeConversionLossKind.None)))) {
                var reasons = assessment.Diagnostics.Concat(info.ReadDiagnostics).Where(d => d.Severity == OfficeDiagnosticSeverity.Error ||
                    d.LossKind != OfficeConversionLossKind.None).Take(3).Select(d => d.Code + " " + d.Location + " " + d.Message);
                return ToolResultDocument.Failure("Conversion stopped", string.Join(" ", reasons));
            }
            foreach (var item in assessment.Diagnostics.Take(100))
                warnings.Add(new ToolItem(item.Code, item.Code, item.Message, ToolState.Warning, "Conversion"));
            using var output = new MemoryStream();
            project.Save(output, save);
            output.Position = 0;
            var verification = OfficeIMO.Workflows.ProjectOutputVerification.CreateLoadOptions(save.Format, limits.MaxInputBytes);
            using var check = ProjectDocument.Load(output, verification);
            var result = check.Inspect();
            check.Validate().ThrowIfErrors();
            if (result.DefaultSaveFormat != save.Format || result.TaskCount != info.TaskCount)
                throw new InvalidDataException("Reopening the output did not confirm the requested format and task count.");
            download = new BrowserConversionArtifact(output.ToArray(), native ? "schedule.mpp" : "schedule.xml",
                native ? "application/vnd.ms-project" : "application/xml");
            title = native ? "MPP14 copy ready" : "Project XML ready";
        }
        var report = new StringBuilder("UID\tName\tStart\tFinish\n");
        foreach (var task in project.AllTasks.Where(t => t.Uid > 0 && t.IsNull != true)) {
            string label = (task.Name ?? "").Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
            report.AppendLine(FormattableString.Invariant($"{task.Uid}\t{label}\t{task.Start:yyyy-MM-dd HH:mm}\t{task.Finish:yyyy-MM-dd HH:mm}"));
            if (report.Length > 4_000_000) throw new InvalidDataException("The task list exceeds the browser report limit.");
        }
        string text = report.ToString();
        var list = new BrowserConversionArtifact(Encoding.UTF8.GetBytes(text), "schedule-tasks.txt", "text/plain");
        var artifacts = session.ReplaceArtifacts((download, "primary"), (list, download != null ? "report" : "primary"));
        var verdict = new ToolVerdict(warnings.Any(w => w.State == ToolState.Warning) ? ToolTone.Warn : ToolTone.Good,
            title,
            "The task list uses stored dates. No dates or costs were recalculated." +
            (text.Length > 32000 ? " Download the task list to see all rows." : ""));
        return new ToolResultDocument(true, verdict, [
            new("Format", info.DefaultSaveFormat.ToString()),
            new("Tasks", info.TaskCount.ToString(CultureInfo.InvariantCulture)),
            new("Milestones", info.MilestoneCount.ToString(CultureInfo.InvariantCulture)),
            new("Resources", info.ResourceCount.ToString(CultureInfo.InvariantCulture)),
            new("Assignments", info.AssignmentCount.ToString(CultureInfo.InvariantCulture))
        ], warnings.ToArray(), artifacts, new ToolPreview("text", Text: text.Length <= 32000 ? text : text[..32000]), 0);
    }

    private static BrowserConversionArtifact ExportGantt(ProjectView view) {
        var pages = view.Render();
        if (pages.Count == 0) throw new InvalidDataException("No tasks to render.");
        int remaining = 16 * 1024 * 1024;
        byte[] Page(int index) {
            byte[] svg = pages[index].Drawing.ToImage(new OfficeImageExportOptions {
                Format = OfficeImageExportFormat.Svg, SvgSizeUnit = OfficeSvgSizeUnit.Point, BackgroundColor = OfficeColor.Transparent
            }).Bytes;
            remaining -= svg.Length;
            if (remaining < 0) throw new InvalidDataException("The Gantt report exceeds 16 MiB.");
            return svg;
        }
        if (pages.Count == 1) return new BrowserConversionArtifact(Page(0), "schedule.svg", "image/svg+xml");
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
            for (int i = 0; i < pages.Count; i++) {
                var entry = archive.CreateEntry(FormattableString.Invariant($"schedule-{i + 1:D2}.svg"));
                entry.LastWriteTime = new DateTimeOffset(2000, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var stream = entry.Open();
                stream.Write(Page(i));
            }
        }
        return new BrowserConversionArtifact(buffer.ToArray(), "schedule.zip", "application/zip");
    }
}
