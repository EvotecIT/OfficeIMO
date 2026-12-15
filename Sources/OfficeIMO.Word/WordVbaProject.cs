using OfficeIMO.Core.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>A VBA project attached to a Word document. Reading it never executes macro code.</summary>
public sealed class WordVbaProject {
    private readonly WordDocument _document;
    private readonly string _relationshipId;

    internal WordVbaProject(WordDocument document, string relationshipId) {
        _document = document;
        _relationshipId = relationshipId;
    }

    /// <summary>Gets the owning document.</summary>
    public WordDocument Document => _document;

    /// <summary>Gets the attached project's package URI.</summary>
    public string PartUri => EnsureAttached().PartName;

    /// <summary>Gets the names of the project's standard, class, host document and designer modules.</summary>
    public IReadOnlyList<string> Modules {
        get {
            WordPartView part = EnsureAttached();
            return OfficeVbaProjectInspector.GetModuleNames(WordDocument.ReadVbaPart(part, OfficeVbaProjectInfo.DefaultMaxProjectBytes));
        }
    }

    /// <summary>Reads the attached project bytes subject to the specified maximum size.</summary>
    public byte[] ToBytes(long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
        return WordDocument.ReadVbaPart(EnsureAttached(), maxBytes);
    }

    /// <summary>Saves the attached project bytes to a file, subject to the specified maximum size.</summary>
    public void Save(string path, long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) =>
        OfficeFileCommit.WriteAllBytes(path, ToBytes(maxBytes));

    /// <summary>Removes this project from its document.</summary>
    public void Remove() {
        EnsureAttached();
        _document.RemoveVbaProject();
    }

    private WordPartView EnsureAttached() {
        WordPartView? part = _document.GetVbaPart(out string? id);
        if (part == null || id != _relationshipId)
            throw new InvalidOperationException("The VBA project has been removed or replaced.");
        return part;
    }
}
