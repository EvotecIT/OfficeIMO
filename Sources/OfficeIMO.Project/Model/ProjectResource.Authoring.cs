namespace OfficeIMO.Project;

public sealed partial class ProjectResource {
    /// <summary>Registers a document-local resource alias for deferred assignments.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetAlias(string alias) => Document.RegisterResourceAlias(alias, this);
    /// <summary>Sets a material resource kind and its label.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetMaterial(string label) { Type = ProjectResourceType.Material; MaterialLabel = label; }
}
