namespace OfficeIMO.Project;

public sealed partial class ProjectTask {
    /// <summary>Registers an explicit document-local alias for deferred relationships, without persisting it.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetAlias(string alias) => Document.RegisterTaskAlias(alias, this);
    /// <summary>Sets stored start and finish dates without scheduling.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetDates(DateTime start, DateTime finish) { Start = start; Finish = finish; }
    /// <summary>Marks a zero-duration milestone, or sets the stored milestone flag when the value is not true.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetMilestone(bool? value) {
        IsMilestone = value;
        if (value == true) Duration = ProjectDuration.WorkingMinutes(0);
    }
    /// <summary>Queues a dependency on a forward task alias; ProjectDocument.ResolveReferences validates and applies the batch.</summary>
    public ProjectTask After(string alias, ProjectDependencyType type = ProjectDependencyType.FinishToStart, ProjectDuration? lag = null) {
        EnsureAttached(); Document.QueueDependency(this, alias, type, lag); return this;
    }
    /// <summary>Queues a resource assignment; ProjectDocument.ResolveReferences validates and applies the batch.</summary>
    public ProjectTask Assign(string alias, ProjectUnits? units = null) { EnsureAttached(); Document.QueueAssignment(this, alias, units); return this; }
    /// <summary>Sets a custom field's text by its Microsoft Project field ID.</summary>
    public ProjectTask SetText(string fieldId, string value) {
        var field = CustomFields.FirstOrDefault(f => f.FieldId == fieldId) ?? CustomFields.Add();
        field.FieldId = fieldId; field.Value = value; return this;
    }
}
