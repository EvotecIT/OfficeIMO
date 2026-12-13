namespace OfficeIMO.Project;

/// <summary>A stored link to an inserted schedule. Reading a reference never opens or resolves it.</summary>
public sealed class ProjectSubprojectReference {
    internal ProjectSubprojectReference(string name, bool? readOnly) {
        Name = name;
        IsReadOnly = readOnly;
    }

    /// <summary>Source text, which can include a path. Treat it as untrusted input.</summary>
    public string Name { get; }
    /// <summary>Whether the producer marked this insertion read-only. Null if unspecified.</summary>
    public bool? IsReadOnly { get; }
}
