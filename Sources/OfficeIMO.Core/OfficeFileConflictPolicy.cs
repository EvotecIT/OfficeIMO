namespace OfficeIMO;

/// <summary>Controls what a save, export or conversion does when its destination file already exists.</summary>
public enum OfficeFileConflictPolicy {
    /// <summary>Atomically replace the existing file once the new output is complete.</summary>
    Replace = 0,

    /// <summary>Fail without writing when the destination exists.</summary>
    Fail = 1,

    /// <summary>
    /// Write to the first free numbered file name next to the destination. Only calls that return the written
    /// path accept it; a save that returns nothing rejects it.
    /// </summary>
    Rename = 2
}
