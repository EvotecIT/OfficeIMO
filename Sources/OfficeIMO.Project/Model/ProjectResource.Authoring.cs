namespace OfficeIMO.Project;

public sealed partial class ProjectResource {
    /// <summary>Sets a material resource kind and its label.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetMaterial(string label) { Type = ProjectResourceType.Material; MaterialLabel = label; }
}
