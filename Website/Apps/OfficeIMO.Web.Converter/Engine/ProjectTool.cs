using System.Globalization;
using System.Text;
using OfficeIMO.Project;
using OfficeIMO.Web.Converter.Models;

namespace OfficeIMO.Web.Converter.Engine;

internal static class ProjectTool {
    internal static ToolResultDocument Run(ToolSession session, ToolOptions options) {
        session.ReplaceArtifacts();
        var input = session.Input();
        string uidText = options.Text("uid").Trim();
        string name = options.Text("name").Trim();
        bool edit = uidText.Length != 0 || name.Length != 0;
        int uid = 0;
        if (edit && (!int.TryParse(uidText, NumberStyles.None, CultureInfo.InvariantCulture, out uid) || uid < 1 ||
                     name.Length is 0 or > 255 || name.Any(char.IsControl)))
            return ToolResultDocument.Failure("Check both fields", "Enter a positive task UID and a single-line name up to 255 characters, or leave both fields blank.");

        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.SourceName = input.Name;
        if (edit) limits.AccessMode = DocumentAccessMode.ReadWrite;
        using var buffer = new MemoryStream(input.Bytes, writable: false);
        using var project = ProjectDocument.Load(buffer, limits);
        var info = project.Inspect();
        var warnings = info.ReadDiagnostics.Select(d => new ToolItem(d.Code, d.Code, d.Message,
            d.Severity == OfficeDiagnosticSeverity.Information ? ToolState.Info : ToolState.Warning, "File details")).ToList();
        BrowserConversionArtifact? edited = null;
        if (edit) {
            if (info.DefaultSaveFormat != ProjectFileFormat.Mpp14)
                return ToolResultDocument.Failure("This format supports inspection only", "Use an MPP14 schedule to rename a task.");
            var task = project.AllTasks.SingleOrDefault(t => t.Uid == uid && t.IsNull != true);
            if (task == null) return ToolResultDocument.Failure("Task UID not found", "Choose a task UID from the task list.");
            task.Name = name;
            using var output = new MemoryStream();
            project.Save(output, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14, MaxOutputBytes = limits.MaxInputBytes });
            output.Position = 0;
            using var check = ProjectDocument.Load(output, ProjectLoadOptions.UntrustedDefaults);
            if (check.Tasks.GetByUid(uid).Name != name || check.Inspect().TaskCount != info.TaskCount)
                throw new InvalidDataException("The saved schedule did not retain the requested task change.");
            edited = new BrowserConversionArtifact(output.ToArray(), "schedule-edited.mpp", "application/vnd.ms-project");
        }
        var report = new StringBuilder("UID\tName\tStart\tFinish\n");
        foreach (var task in project.AllTasks.Where(t => t.Uid > 0 && t.IsNull != true)) {
            string label = (task.Name ?? "").Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
            report.AppendLine(FormattableString.Invariant($"{task.Uid}\t{label}\t{task.Start:yyyy-MM-dd HH:mm}\t{task.Finish:yyyy-MM-dd HH:mm}"));
            if (report.Length > 4_000_000) throw new InvalidDataException("The task list exceeds the browser report limit.");
        }
        string text = report.ToString();
        var list = new BrowserConversionArtifact(Encoding.UTF8.GetBytes(text), "schedule-tasks.txt", "text/plain");
        var artifacts = session.ReplaceArtifacts((edited, "primary"), (list, edit ? "report" : "primary"));
        var verdict = new ToolVerdict(warnings.Any(w => w.State == ToolState.Warning) ? ToolTone.Warn : ToolTone.Good,
            edit ? "Task renamed in a new copy" : "Schedule inspected",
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
}
