namespace OfficeIMO.Excel;

/// <summary>A VBA project attached to an Excel workbook. Reading it never executes macro code.</summary>
public sealed class ExcelMacroProject {
    private readonly object _identity;

    internal ExcelMacroProject(ExcelDocument document, object identity) {
        Document = document;
        _identity = identity;
    }

    /// <summary>Gets the owning workbook.</summary>
    public ExcelDocument Document { get; }

    /// <summary>Gets the attached project's package URI.</summary>
    public string PartUri => Locking.ExecuteRead(Document.EnsureLock(), () => {
        return Document.GetAttachedMacroProject(_identity).Name;
    });

    /// <summary>Reads the attached project's bytes subject to the specified maximum size.</summary>
    public byte[] ToBytes(long maximumBytes = OfficeVbaProjectInfo.DefaultMaximumProjectBytes) => Locking.ExecuteRead(Document.EnsureLock(), () => {
        Document.GetAttachedMacroProject(_identity);
        return Document.ExtractMacros(maximumBytes);
    });

    /// <summary>Saves the attached project bytes to a file.</summary>
    public void Save(string path, long maximumBytes = OfficeVbaProjectInfo.DefaultMaximumProjectBytes) => Locking.ExecuteRead(Document.EnsureLock(), () => {
        Document.GetAttachedMacroProject(_identity);
        Document.SaveMacros(path, maximumBytes);
    });

    /// <summary>Removes this project from its workbook.</summary>
    public void Remove() => Locking.ExecuteWrite(Document.EnsureLock(), () => {
        Document.GetAttachedMacroProject(_identity);
        Document.RemoveMacros();
    });
}
