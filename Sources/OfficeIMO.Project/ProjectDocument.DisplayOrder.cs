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
        int displayId = 0;
        foreach (var task in AllTasks) task.AssignDisplayId(task.Uid == 0 ? 0 : ++displayId, overwrite);
        displayId = 0;
        foreach (var resource in Resources) resource.AssignDisplayId(resource.Uid == 0 ? 0 : ++displayId, overwrite);
    }
}
