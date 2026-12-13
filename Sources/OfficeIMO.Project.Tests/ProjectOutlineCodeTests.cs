namespace OfficeIMO.Project.Tests;

public sealed class ProjectOutlineCodeTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void BrokenSharedScalarLookupIdentitiesBlockSave(bool changeTable) {
        using var project = ProjectDocument.Load(ProjectResourceCapacityTests.Fixture("fields"));
        var table = project.LookupTables[0];
        if (changeTable) table.Guid = System.Guid.NewGuid();
        else table.Values.Single(v => v.Value == "Ready").Guid = System.Guid.NewGuid();
        Assert.True(project.Validate().HasErrors);
        using var output = new MemoryStream();
        Assert.Throws<InvalidDataException>(() => project.Save(output));
        Assert.Empty(output.ToArray());
    }
    [Fact]
    public void ProducerSharedScalarLookupFeedsFormulasAndExplicitSelection() {
        using var project = ProjectDocument.Load(ProjectResourceCapacityTests.Fixture("fields"));
        var definition = project.CustomFields.Single(f => f.FieldId == "188743734");
        var table = definition.LookupTable!;
        Assert.NotNull(table); Assert.Same(table, project.LookupTables.Single(t => t.Guid == table.Guid));
        var task = project.Tasks.GetByUid(1);
        project.SetCustomFieldValue(task, definition, table.Values.Single(v => v.Value == "Waiting"));
        var formula = project.CustomFields.Add(); formula.FieldId = "188743737"; formula.Formula = "[Text2]";
        var result = project.CalculateCustomFields(new ProjectCustomFieldCalculationOptions { CultureName = "pl-PL" });
        result.Report.ThrowIfErrors();
        Assert.Equal("Waiting", result.Values.Single(v => v.EntityUid == task.Uid && v.FieldId == formula.FieldId).Value);
        using var copy = project.Clone(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        var selected = copy.Tasks.GetByUid(1).CustomFields.Single(v => v.FieldId == definition.FieldId);
        Assert.Equal("Waiting", selected.Value); Assert.NotNull(selected.ValueGuid);
    }
    [Fact]
    public void ProducerHierarchyUsesLookupGuidAndKeepsTypedEditsAcrossXmlReopen() {
        using var project = ProjectDocument.Load(ProjectResourceCapacityTests.Fixture("outline"));
        var table = Assert.Single(project.LookupTables);
        var task = project.Tasks.GetByUid(1);
        Assert.Equal("Design.01", project.GetCustomFieldValue(task, Code(project)));
        Assert.Equal(2, table.Masks.Count); Assert.Equal(2, table.Values.Count);
        using var unchanged = new MemoryStream(); project.Save(unchanged);
        Assert.Equal(File.ReadAllBytes(ProjectResourceCapacityTests.Fixture("outline")), unchanged.ToArray());
        table.Values[1].Value = "02";
        using var copy = project.Clone();
        Assert.Equal("Design.02", copy.GetCustomFieldValue(copy.Tasks.GetByUid(1), Code(copy)));
        long revision = project.Revision;
        Assert.Throws<InvalidDataException>(() => project.SetCustomFieldValue(task, Code(project), table.Values[0]));
        Assert.Equal(revision, project.Revision);
        project.SetCustomFieldValue(task, Code(project), table.Values[1]);
        Assert.Equal("Design.02", project.GetCustomFieldValue(task, Code(project)));
        table.Values[1].Value = "wrong";
        Assert.Contains(project.Validate().Diagnostics, d => d.Code == "PROJECT_OUTLINE_SELECTION");
        using var rejected = new MemoryStream(); Assert.Throws<InvalidDataException>(() => project.Save(rejected)); Assert.Empty(rejected.ToArray());
    }
    [Fact]
    public void SetOutlineCodeValueRepairsLegacyScalarSelectionPayload() {
        using var project = ProjectDocument.Load(ProjectResourceCapacityTests.Fixture("outline"));
        var table = Assert.Single(project.LookupTables);
        var task = project.Tasks.GetByUid(1);
        var selected = Assert.Single(task.OutlineCodes);
        selected.Value = "legacy";
        selected.DurationFormat = ProjectDurationFormat.Days;
        Assert.Contains(project.Validate().Diagnostics, d => d.Code == "PROJECT_OUTLINE_SELECTION");

        project.SetCustomFieldValue(task, Code(project), table.Values[1]);

        Assert.Null(selected.Value);
        Assert.Null(selected.DurationFormat);
        Assert.DoesNotContain(project.Validate().Diagnostics, d => d.Code == "PROJECT_OUTLINE_SELECTION");
        Assert.Equal("Design.01", project.GetCustomFieldValue(task, Code(project)));
    }
    [Fact]
    public void InvalidOutlineReferencesAndCyclesAreRejectedBeforeSerialization() {
        using var project = ProjectDocument.Load(ProjectResourceCapacityTests.Fixture("outline"));
        var table = project.LookupTables[0]; var task = project.Tasks.GetByUid(1);
        task.OutlineCodes[0].ValueGuid = System.Guid.NewGuid();
        Assert.Contains(project.Validate().Diagnostics, d => d.Code == "PROJECT_OUTLINE_SELECTION");
        task.OutlineCodes[0].ValueGuid = table.Values[1].Guid;
        table.Values[0].ParentId = table.Values[1].Id;
        Assert.Contains(project.Validate().Diagnostics, d => d.Code == "PROJECT_OUTLINE_HIERARCHY");
        table.Values[0].ParentId = 0;
        var resource = project.Resources.AddWork("Engineer");
        Assert.Throws<ArgumentException>(() => project.SetCustomFieldValue(resource, Code(project), table.Values[1]));
        table.Values.Remove(table.Values[1]);
        Assert.Contains(project.Validate().Diagnostics, d => d.Code == "PROJECT_OUTLINE_SELECTION");
    }

    [Fact]
    public void OutlineMasksRequireAnExplicitLength() {
        using var project = ProjectDocument.Load(ProjectResourceCapacityTests.Fixture("outline"));
        var table = Assert.Single(project.LookupTables); var task = project.Tasks.GetByUid(1);
        table.Masks[0].Length = null;
        Assert.Contains(project.Validate().Diagnostics, diagnostic => diagnostic.Code == "PROJECT_OUTLINE_HIERARCHY");
        Assert.True(project.AssessSave().HasErrors);
        Assert.Throws<InvalidDataException>(() => project.GetCustomFieldValue(task, Code(project)));
        Assert.Throws<InvalidDataException>(() => project.SetCustomFieldValue(task, Code(project), table.Values[1]));
    }

    private static ProjectCustomFieldDefinition Code(ProjectDocument project) => project.CustomFields.Single(f => f.FieldId == "188744096");
}
