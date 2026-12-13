using OfficeIMO.Project;

internal static class OutlineCodeProof {
    internal static int Create(string input, string output) {
        if (Directory.Exists(output)) throw new IOException("Choose a new output directory.");
        Directory.CreateDirectory(output);
        using var edited = ProjectDocument.Load(input);
        edited.LookupTables.Single().Values[1].Value = "02";
        edited.Save(Path.Combine(output, "edited.xml"));
        using var authored = ProjectDocument.Create();
        authored.Calendar = authored.Calendars.AddStandardWorkingWeek();
        authored.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        var task = authored.Tasks.Add("Concept"); task.Duration = ProjectDuration.WorkingDays(1);
        var table = authored.LookupTables.Add(); table.Guid = Guid.NewGuid();
        table.AllLevelsRequired = true; table.OnlyTableValuesAllowed = true;
        var mask = table.Masks.Add(); mask.Level = 1; mask.Type = ProjectLookupMaskType.Characters; mask.Length = 0; mask.Separator = ".";
        mask = table.Masks.Add(); mask.Level = 2; mask.Type = ProjectLookupMaskType.Numbers; mask.Length = 2; mask.Separator = "-";
        var root = table.Values.Add(); root.Id = 1; root.ParentId = 0; root.Type = ProjectLookupValueType.Text; root.Value = "Design"; root.Guid = Guid.NewGuid();
        var leaf = table.Values.Add(); leaf.Id = 2; leaf.ParentId = 1; leaf.Type = ProjectLookupValueType.Text; leaf.Value = "03"; leaf.Guid = Guid.NewGuid();
        var field = authored.CustomFields.Add(); field.FieldId = "188744096"; field.FieldName = "Outline Code1"; field.Alias = "Discipline"; field.LookupTable = table;
        authored.SetCustomFieldValue(task, field, leaf);
        authored.Save(Path.Combine(output, "authored.xml"));
        Console.WriteLine("Edited Design.02; authored Design.03.");
        return 0;
    }
}
