namespace OfficeIMO;

/// <summary>Controls whether a document may be modified after it is opened.</summary>
public enum OfficeDocumentAccessMode {
    /// <summary>The document can be inspected but cannot be changed or saved.</summary>
    ReadOnly,
    /// <summary>The document can be changed and saved explicitly.</summary>
    ReadWrite
}

/// <summary>Controls when changes are written to associated storage.</summary>
public enum OfficeDocumentPersistenceMode {
    /// <summary>Changes are written only by an explicit save operation.</summary>
    Explicit,
    /// <summary>Changes are written during disposal and persistence failures are propagated.</summary>
    SaveOnDispose
}

/// <summary>Common lifecycle policy for a newly created document.</summary>
[PowerForge.Fluent.Fluent]
public class OfficeCreateOptions {
    /// <summary>Controls when the document is written to its associated destination.</summary>
    public OfficeDocumentPersistenceMode PersistenceMode { get; set; } = OfficeDocumentPersistenceMode.Explicit;
}

/// <summary>Common lifecycle and reporting policy for a loaded document.</summary>
[PowerForge.Fluent.Fluent]
public class OfficeLoadOptions : OfficeCreateOptions {
    /// <summary>Controls whether the loaded document may be modified.</summary>
    public OfficeDocumentAccessMode AccessMode { get; set; } = OfficeDocumentAccessMode.ReadWrite;

    /// <summary>
    /// Receives what the load could not carry over from the source. It runs once for each load, also when nothing was lost, and
    /// before a refused load throws. If it throws, the load fails with that exception and nothing is saved.
    /// </summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }
}
