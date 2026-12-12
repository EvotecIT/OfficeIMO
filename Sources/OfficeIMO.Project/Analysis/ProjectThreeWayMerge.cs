namespace OfficeIMO.Project;

internal sealed partial class ProjectThreeWayMerge {
    private readonly ProjectComparisonIndex _ancestor, _local, _incoming;
    private readonly CancellationToken _token;
    private readonly SortedDictionary<string, ProjectMergeConflict> _conflicts = new(StringComparer.Ordinal);

    internal ProjectThreeWayMerge(ProjectDocument ancestor, ProjectDocument local, ProjectDocument incoming, CancellationToken token) {
        _token = token;
        _ancestor = new ProjectComparisonIndex(ancestor, token);
        _local = new ProjectComparisonIndex(local, token);
        _incoming = new ProjectComparisonIndex(incoming, token);
    }

    private void Conflict(string path, ProjectMergeConflictKind kind) {
        if (!_conflicts.ContainsKey(path))
            _conflicts.Add(path, new ProjectMergeConflict(path, kind, _ancestor.Value(path), _local.Value(path), _incoming.Value(path)));
    }

    private void CheckIdentity(ProjectComparisonIndex branch, ProjectComparisonIndex other) {
        foreach (var pair in branch.Owners) {
            _token.ThrowIfCancellationRequested();
            string path = pair.Key;
            if (pair.Value is ProjectDependency link && (link.Predecessor == null || link.CrossProject == true || !string.IsNullOrEmpty(link.CrossProjectName)))
                Conflict(path + "/Predecessor", ProjectMergeConflictKind.ExternalReference);
            if (pair.Value is not (ProjectDocument or ProjectEntity or ProjectCustomFieldDefinition)) continue;
            if (other.Owners.ContainsKey(path) && !Equals(branch.Value(path + "/Guid"), other.Value(path + "/Guid")))
                Conflict(path + "/Guid", ProjectMergeConflictKind.Identity);
            if (pair.Value is ProjectEntity && !_ancestor.Owners.ContainsKey(path) && other.Owners.ContainsKey(path)
                && branch.Value(path + "/Guid") == null)
                Conflict(path + "/Uid", ProjectMergeConflictKind.Identity);
        }
    }

    internal void Apply(ProjectDocument copy) {
        CheckIdentity(_ancestor, _local);
        CheckIdentity(_ancestor, _incoming);
        CheckIdentity(_local, _incoming);
        CheckIdentity(_incoming, _local);
        var target = new ProjectComparisonIndex(copy, _token);
        var expected = new Dictionary<string, object?>(_local.Values, StringComparer.Ordinal);
        foreach (var change in _ancestor.ChangesTo(_local, _token)) {
            if (_ancestor.Owners.ContainsKey(change.Owner) && _local.Owners.ContainsKey(change.Owner) && !_incoming.Owners.ContainsKey(change.Owner))
                Conflict(change.Path, ProjectMergeConflictKind.DeleteModify);
        }
        foreach (var change in _ancestor.ChangesTo(_incoming, _token)) {
            string path = change.Path;
            string owner = change.Owner;
            object? current = _local.Value(path);
            if (_ancestor.Owners.ContainsKey(owner) && !_local.Owners.ContainsKey(owner) && _incoming.Owners.ContainsKey(owner)) {
                Conflict(path, ProjectMergeConflictKind.DeleteModify);
                continue;
            }
            if (Equals(current, change.After)) continue;
            if (!Equals(current, change.Before)) {
                Conflict(path, _incoming.Owners.ContainsKey(owner) ? ProjectMergeConflictKind.DivergentValue : ProjectMergeConflictKind.DeleteModify);
                continue;
            }
            if (!_incoming.Owners.TryGetValue(owner, out var source) || !target.Owners.TryGetValue(owner, out var destination) ||
                !_ancestor.Owners.ContainsKey(owner) || !CopyField(source, destination, change.Field)) {
                Conflict(path, ProjectMergeConflictKind.UnsupportedChange);
                continue;
            }
            if (change.After == null) expected.Remove(path);
            else expected[path] = change.After;
        }
        // Check the actual result, including any coupled setter effects and format defaults.
        var actual = new ProjectComparisonIndex(copy, _token);
        foreach (var path in expected.Keys.Union(actual.Values.Keys, StringComparer.Ordinal)) {
            _token.ThrowIfCancellationRequested();
            if (!Equals(expected.TryGetValue(path, out var value) ? value : null, actual.Value(path)))
                Conflict(path, ProjectMergeConflictKind.UnsupportedChange);
        }
        if (_conflicts.Count > 0) throw new ProjectMergeConflictException(_conflicts.Values.ToList().AsReadOnly());
    }
}
