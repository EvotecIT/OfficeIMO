namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    private void WriteRates(ProjectNativeTableEditor editor, ProjectResource resource, string path) {
        if (resource.Type != ProjectResourceType.Work ||
            resource.Rates.Any(r => !r.Table.HasValue || (uint)r.Table.Value > 4)) return;
        var tables = new Dictionary<uint, byte[]>();
        for (int index = 0; index < 5; index++) {
            uint field = ProjectNativeRates.FirstRateField + (uint)index;
            var rows = resource.Rates.Where(r => r.Table == (ProjectCostRateTable)index).ToArray();
            var original = editor.SourceValue(resource.Uid, field);
            if (rows.Length == 0 && !original.HasValue) continue;
            if (!editor.HasField(field) || ProjectNativeRates.Encode(rows, original, _token) is not byte[] data) return;
            if (!original.HasValue || !original.Value.Copy().SequenceEqual(data)) tables.Add(field, data);
        }
        foreach (var table in tables) editor.Set(resource.Uid, table.Key, table.Value);
        HandleTree(path + "/Rate");
    }
}
