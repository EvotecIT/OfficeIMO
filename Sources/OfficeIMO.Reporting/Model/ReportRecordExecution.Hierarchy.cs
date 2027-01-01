using System.Data;
using System.Globalization;

namespace OfficeIMO.Reporting.Model;

internal sealed partial class ReportRecordExecution {
    // Visit parents before their children, sorting siblings by the signed instance ID.
    // Avoid recursion on application-provided chains, including disconnected cycles.
    private static IEnumerable<OrderedGroup> OrderHierarchy(IReadOnlyList<DataRow> rows, string instanceField,
        string parentField, ReportScope scope, CancellationToken token) {
        var instances = new Dictionary<int, DataRow>();
        var children = new Dictionary<int, List<int>>();
        var roots = new List<int>();
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            if (ReportScope.Field(row, instanceField) is not int id || instances.ContainsKey(id)) {
                throw new ReportException("REPORT_GROUP_HIERARCHY", instanceField, "Every instance requires a unique Int32 ID.");
            }
            instances.Add(id, row);
            if (ReportScope.Field(row, parentField) is not { } value) {
                roots.Add(id);
            } else if (value is int parent) {
                if (!children.TryGetValue(parent, out var siblings)) children.Add(parent, siblings = new List<int>());
                siblings.Add(id);
            } else {
                throw new ReportException("REPORT_GROUP_HIERARCHY", parentField, "Parent IDs must be Int32 or null.");
            }
        }

        var pending = new Stack<(int Id, int Depth)>();
        Push(roots, 0);
        int visited = 0;
        while (pending.Count != 0) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            var (id, depth) = pending.Pop();
            visited++;
            children.TryGetValue(id, out var branch);
            yield return new OrderedGroup(id.ToString(CultureInfo.InvariantCulture), [instances[id]], id, depth, branch?.Count ?? 0);
            if (branch is not null) Push(branch, depth + 1);
        }
        if (visited != instances.Count) {
            throw new ReportException("REPORT_GROUP_HIERARCHY", parentField, "A parent ID is missing or the hierarchy contains a cycle.");
        }

        void Push(List<int> ids, int depth) {
            SpendGroupSort(ids.Count, scope);
            ids.Sort();
            for (int i = ids.Count - 1; i >= 0; i--) {
                token.ThrowIfCancellationRequested();
                pending.Push((ids[i], depth));
            }
        }
    }
}
