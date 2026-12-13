namespace OfficeIMO.Project.Tests;

public sealed class ProjectInlineLookupValidationTests {
    [Fact]
    public void AFieldKeepsOneLookupTableAndCanBeDetachedFromIt() {
        using var document = ProjectDocument.Create();
        var field = document.CustomFields.Add();
        field.FieldId = "188743731";
        var own = field.InlineLookup.Values.Add(); own.Id = 1; own.Value = "Old";
        var replaced = field.LookupTable!;
        var shared = document.LookupTables.Add();
        var choice = shared.Values.Add(); choice.Id = 1; choice.Value = "New";

        field.LookupTable = shared;
        Assert.DoesNotContain("Old", document.ToXml());
        Assert.Same(shared, field.LookupTable);
        Assert.Throws<InvalidOperationException>(() => replaced.AddTextValue("Later"));
        field.LookupTable = null;
        Assert.Null(field.LookupTable);

        // Older files link the table to the field instead.
        shared.FieldId = field.FieldId;
        Assert.Same(shared, field.LookupTable);
        field.LookupTable = null;
        Assert.Null(field.LookupTable);

        field.RestrictValues = true;
        var task = document.Tasks.Add("Task");
        var value = task.CustomFields.Add(); value.FieldId = field.FieldId; value.Value = "Kept";
        Assert.Equal("Kept", document.GetCustomFieldValue(task, field));
    }

    [Fact]
    public void InlineOutlineSelectionsMustMatchAnEntry() {
        using var document = ProjectDocument.Create();
        var field = document.CustomFields.Add(); field.FieldId = "188744096";
        var entry = field.InlineLookup.Values.Add(); entry.Id = 1; entry.Value = "A";
        var selection = document.Tasks.Add("Task").OutlineCodes.Add(); selection.FieldId = field.FieldId; selection.ValueId = "1";
        Assert.DoesNotContain(document.Validate().Diagnostics, d => d.Code == "PROJECT_OUTLINE_SELECTION");
        selection.ValueId = "999";
        Assert.Contains(document.Validate().Diagnostics, d => d.Code == "PROJECT_OUTLINE_SELECTION");
    }

    [Fact]
    public void AFieldReadFromItsTableIsRejectedAfterTheTableNamesAnotherField() {
        using var document = ProjectDocument.Create();
        var task = document.Tasks.Add("Task");
        var table = document.LookupTables.Add(); table.FieldId = "188744096";
        var entry = table.Values.Add(); entry.Id = 1; entry.Value = "A";
        var field = table.Field!;
        table.FieldId = "188744098";
        Assert.Throws<ArgumentException>(() => document.SetCustomFieldValue(task, field, entry));
        document.SetCustomFieldValue(task, table.Field!, entry);
        Assert.Equal("A", document.GetCustomFieldValue(task, table.Field!));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AMalformedTableReferenceStaysUntilTheFieldIsDetached(bool detach) {
        using var source = ProjectDocument.Create();
        source.CustomFields.Add().FieldId = "188743731";
        string xml = source.ToXml().Replace("<FieldID>188743731</FieldID>", "<FieldID>188743731</FieldID><Ltuid>not-a-guid</Ltuid>");
        using var document = ProjectDocument.Load(new MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml)));
        if (detach) document.CustomFields[0].LookupTable = null;
        else document.CustomFields[0].Alias = "Renamed";
        Assert.True(document.IsModified);
        Assert.Equal(!detach, document.ToXml().Contains("not-a-guid"));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("New")]
    [InlineData("Old")]
    public void AMalformedValueGuidStaysUntilTheValueIsReplaced(string? replacement) {
        using var source = ProjectDocument.Create();
        var field = source.CustomFields.Add(); field.FieldId = "188743731";
        source.SetCustomFieldValue(source.Tasks.Add("Task"), field, "Old");
        string xml = source.ToXml().Replace("<Value>Old</Value>", "<Value>Old</Value><ValueGUID>not-a-guid</ValueGUID>");
        using var document = ProjectDocument.Load(new MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml)));
        document.Tasks[0].Name = "Renamed";
        if (replacement != null) document.SetCustomFieldValue(document.Tasks[0], document.CustomFields[0], replacement);
        string saved = document.ToXml();
        Assert.Contains("Renamed", saved);
        Assert.Equal(replacement == null, saved.Contains("not-a-guid"));
    }

    [Theory]
    [InlineData("task", false)]
    [InlineData("task", true)]
    [InlineData("resource", false)]
    [InlineData("resource", true)]
    [InlineData("assignment", false)]
    [InlineData("assignment", true)]
    public void MissingLookupListsRejectReferencesButAllowUnrestrictedText(string owner, bool defined) {
        using var document = ProjectDocument.Create();
        var task = document.Tasks.Add("Task"); var resource = document.Resources.AddWork("Resource");
        string fieldId = owner == "resource" ? "205521008" : "188743767";
        if (defined) document.CustomFields.Add().FieldId = fieldId;
        var selection = owner == "task" ? task.CustomFields.Add() : owner == "resource" ? resource.CustomFields.Add() : document.Assignments.Add(task, resource).CustomFields.Add();
        selection.FieldId = fieldId; selection.ValueId = "1";
        Assert.Contains(document.Validate().Diagnostics, d => d.Code == "PROJECT_LOOKUP_VALUE_REFERENCE");
        selection.ValueId = null; selection.Value = "10";
        using var copy = document.Clone(); copy.Validate().ThrowIfErrors();
        var reopened = owner == "task" ? copy.Tasks[0].CustomFields.Single() : owner == "resource" ? copy.Resources[0].CustomFields.Single() : copy.Assignments[0].CustomFields.Single();
        Assert.Equal("10", reopened.Value); Assert.Null(reopened.ValueId);
    }

    [Theory]
    [InlineData("task", "text")]
    [InlineData("resource", "text")]
    [InlineData("assignment", "text")]
    [InlineData("task", "id")]
    [InlineData("resource", "id")]
    [InlineData("assignment", "id")]
    [InlineData("task", "guid")]
    [InlineData("resource", "guid")]
    [InlineData("assignment", "guid")]
    [InlineData("task", "disagreement")]
    [InlineData("resource", "disagreement")]
    [InlineData("assignment", "disagreement")]
    public void InvalidInlineSelectionsAreRejectedBeforeXmlOutput(string owner, string invalid) {
        using var document = ProjectDocument.Create();
        var task = document.Tasks.Add("Task"); var resource = document.Resources.AddWork("Resource");
        var definition = document.CustomFields.Add(); definition.FieldId = owner == "resource" ? "205521008" : "188743767";
        definition.RestrictValues = invalid == "text";
        var entry = definition.InlineLookup.Values.Add(); entry.Id = 1; entry.Value = "10"; entry.Guid = Guid.Parse("FE8E76CE-E116-492D-B215-D94A1599B709");
        var selection = owner == "task" ? task.CustomFields.Add() : owner == "resource" ? resource.CustomFields.Add() : document.Assignments.Add(task, resource).CustomFields.Add();
        selection.FieldId = definition.FieldId;
        if (invalid == "text") selection.Value = "20";
        if (invalid == "id") selection.ValueId = "2";
        if (invalid == "guid") selection.ValueGuid = Guid.Parse("FE8E76CE-E116-492D-B215-D94A1599B710");
        if (invalid == "disagreement") { selection.ValueId = "1"; selection.Value = "20"; }
        long revision = document.Revision;
        Assert.Contains(document.Validate().Diagnostics, d => d.Code == "PROJECT_LOOKUP_VALUE_REFERENCE");
        Assert.Contains(document.AssessSave(new ProjectSaveOptions()).Diagnostics, d => d.Code == "PROJECT_LOOKUP_VALUE_REFERENCE");
        using var bytes = new MemoryStream(); Assert.Throws<InvalidDataException>(() => document.Save(bytes)); Assert.Equal(0, bytes.Length);
        Assert.Equal(revision, document.Revision);
        selection.Value = "10"; selection.ValueId = "1"; selection.ValueGuid = entry.Guid;
        document.Validate().ThrowIfErrors();
        using var copy = document.Clone(); copy.Validate().ThrowIfErrors();
        var reopened = owner == "task" ? copy.Tasks[0].CustomFields.Single() : owner == "resource" ? copy.Resources[0].CustomFields.Single() : copy.Assignments[0].CustomFields.Single();
        Assert.Equal("10", reopened.Value); Assert.Equal("1", reopened.ValueId); Assert.Equal(entry.Guid, reopened.ValueGuid);
    }
}
