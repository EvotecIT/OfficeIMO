using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel;

/// <summary>A VBA project attached to an Excel workbook. Reading it never executes macro code.</summary>
public sealed class ExcelMacroProject {
    private readonly ExcelPartRef _part;

    internal ExcelMacroProject(ExcelDocument document, object part) {
        Document = document;
        _part = ExcelPartRef.FromSdk(part);
    }

    /// <summary>Gets the owning workbook.</summary>
    public ExcelDocument Document { get; }

    /// <summary>Gets the attached project's package URI.</summary>
    public string PartUri => Locking.ExecuteRead(Document.EnsureLock(), () => {
        EnsureAttached();
        return _part.Name;
    });

    /// <summary>Reads the attached project's bytes subject to the specified maximum size.</summary>
    public byte[] ToBytes(long maximumBytes = OfficeVbaProjectInfo.DefaultMaximumProjectBytes) => Locking.ExecuteRead(Document.EnsureLock(), () => {
        EnsureAttached();
        return Document.ExtractMacros(maximumBytes);
    });

    /// <summary>Saves the attached project bytes to a file.</summary>
    public void Save(string path, long maximumBytes = OfficeVbaProjectInfo.DefaultMaximumProjectBytes) => Locking.ExecuteRead(Document.EnsureLock(), () => {
        EnsureAttached();
        Document.SaveMacros(path, maximumBytes);
    });

    /// <summary>Removes this project from its workbook.</summary>
    public void Remove() => Locking.ExecuteWrite(Document.EnsureLock(), () => {
        EnsureAttached();
        Document.RemoveMacros();
    });

    private void EnsureAttached() {
        if (_part.IsNone || !ExcelPartRef.Workbook(Document).Parts.Any(relationship => relationship.Part == _part))
            throw new InvalidOperationException("The VBA project has been removed or replaced.");
    }
}
