using System.Globalization;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows;

public static partial class ProjectReportExtensions {
    private sealed class TablePart {
        internal string Title = "";
        internal string[] Headers = Array.Empty<string>();
        internal string[][] Rows = Array.Empty<string[]>();
    }

    private static bool IsUsage(ProjectView view) => view.Kind == ProjectViewKind.TaskUsage || view.Kind == ProjectViewKind.ResourceUsage || view.Kind == ProjectViewKind.ResourceHistogram;

    private static int[] ColumnWeights(string[] headers) => headers.Select(h => h.Contains("Name") ? 4
        : h == "UID" || h == "Critical" || h == "Summary" ? 1 : 3).ToArray();

    private static IEnumerable<TablePart> TableParts(ProjectView view, CancellationToken token) {
        const int maxColumns = 6;
        for (int c = 0; c < view.Columns.Count; c += maxColumns - 1) {
            var columns = view.Columns.Skip(c).Take(maxColumns - 1).ToList();
            // Keep horizontal continuations independently identifiable even when the caller omitted UID.
            if (view.Columns.Count > maxColumns - 1 && !columns.Contains(ProjectViewColumn.Uid)) columns.Insert(0, ProjectViewColumn.Uid);
            foreach (var part in SplitRows(ProjectView.KindTitle(view.Kind), columns.Select(ProjectView.ColumnTitle).ToArray(),
                view.Rows.Select(row => columns.Select(column => row.GetText(column, view.Culture)).ToArray()), token)) yield return part;
        }
        if (IsUsage(view)) for (int b = 0; b < view.Buckets.Count; b += maxColumns - 1) {
            int offset = b, count = Math.Min(maxColumns - 1, view.Buckets.Count - b);
            foreach (var part in SplitRows("Work hours · " + view.DateText(view.Buckets[b].Start, "yyyy-MM-dd"),
                new[] { "UID / Name" }.Concat(view.Buckets.Skip(b).Take(count).Select(bucket => view.DateText(bucket.Start, "dd MMM yy"))).ToArray(),
                view.Rows.Select(row => new[] { row.Uid.ToString(CultureInfo.InvariantCulture) + " / " + row.Name }
                    .Concat(row.BucketWorkHours.Skip(offset).Take(count).Select(view.HoursText)).ToArray()), token)) yield return part;
        }
        foreach (var part in SplitRows("Status and groups", new[] { "UID", "Name", "Status", "Group" },
            view.Rows.Select(row => new[] { row.Uid.ToString(CultureInfo.InvariantCulture), row.Name, Status(view, row), row.Group }), token)) yield return part;
        if (view.Rows.Any(r => r.BaselineStart.HasValue || r.BaselineFinish.HasValue)) {
            foreach (var part in SplitRows("Baseline dates", new[] { "UID", "Name", "Baseline start", "Baseline finish" },
                view.Rows.Select(row => new[] { row.Uid.ToString(CultureInfo.InvariantCulture), row.Name, ProjectView.DateTimeText(row.BaselineStart, view.Culture), ProjectView.DateTimeText(row.BaselineFinish, view.Culture) }), token)) yield return part;
        }
        if (view.Links.Count > 0) {
            foreach (var part in SplitRows("Dependencies", new[] { "Predecessor UID", "Successor UID", "Type", "Lag" },
                view.Links.Select(link => new[] { link.PredecessorUid.ToString(CultureInfo.InvariantCulture), link.SuccessorUid.ToString(CultureInfo.InvariantCulture), DependencyText(link.Type), link.GetLagText(view.Culture) }), token)) yield return part;
        }
    }

    private static IEnumerable<TablePart> SplitRows(string title, string[] headers, IEnumerable<string[]> values, CancellationToken token) {
        var rows = new List<string[]>();
        foreach (var row in values) {
            token.ThrowIfCancellationRequested(); rows.Add(row);
        }
        yield return new TablePart {
            Title = title + (rows.Count == 0 ? " · no matching rows" : ""),
            Headers = headers, Rows = rows.ToArray()
        };
    }

    private static string DependencyText(ProjectDependencyType type) => type switch {
        ProjectDependencyType.FinishToStart => "Finish to start (FS)",
        ProjectDependencyType.FinishToFinish => "Finish to finish (FF)",
        ProjectDependencyType.StartToStart => "Start to start (SS)",
        ProjectDependencyType.StartToFinish => "Start to finish (SF)",
        _ => type.ToString()
    };
    private static string Status(ProjectView view, ProjectViewRow row) =>
        (view.Kind == ProjectViewKind.ResourceUsage || view.Kind == ProjectViewKind.ResourceHistogram ? "Resource" : row.IsSummary ? "Summary" : "Task")
        + (row.IsCritical ? "; critical" : "");
}
