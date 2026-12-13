namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    /// <summary>Assigns native display IDs in current outline/resource order, preserving reserved UID-zero rows.</summary>
    /// <param name="overwriteExplicit">Set to false to update only missing and automatically assigned IDs.</param>
    public void NormalizeDisplayIds(bool overwriteExplicit = true) {
        EnsureNotDisposed();
        using var update = BeginUpdate();
        AssignDisplayIds(overwriteExplicit);
    }

    private void AssignDisplayIds(bool overwrite) {
        var reserved = new HashSet<int>();
        if (!overwrite)
            foreach (var task in AllTasks)
                if (task.HasExplicitDisplayId) reserved.Add(task.DisplayId!.Value);
        int displayId = 0;
        foreach (var task in AllTasks) {
            if (!overwrite && task.HasExplicitDisplayId) continue;
            task.AssignDisplayId(task.Uid == 0 ? 0 : NextId(), overwrite);
        }
        reserved.Clear();
        if (!overwrite)
            foreach (var resource in Resources)
                if (resource.HasExplicitDisplayId) reserved.Add(resource.DisplayId!.Value);
        displayId = 0;
        foreach (var resource in Resources) {
            if (!overwrite && resource.HasExplicitDisplayId) continue;
            resource.AssignDisplayId(resource.Uid == 0 ? 0 : NextId(), overwrite);
        }

        int NextId() {
            do { displayId++; } while (reserved.Contains(displayId));
            return displayId;
        }
    }
}
