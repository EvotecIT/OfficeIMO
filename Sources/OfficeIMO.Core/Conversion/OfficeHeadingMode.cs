namespace OfficeIMO;

/// <summary>Whether a converter writes a heading it generates, such as a document title or a sheet name.</summary>
public enum OfficeHeadingMode {
    /// <summary>Writes the heading.</summary>
    Include = 0,

    /// <summary>Leaves the heading out.</summary>
    Omit = 1
}
