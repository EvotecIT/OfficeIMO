using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>A VBA project attached to a Word document. Reading it never executes macro code.</summary>
public sealed class WordMacroProject {
    private readonly WordDocument _document;
    private readonly string _relationshipId;

    internal WordMacroProject(WordDocument document, string relationshipId) {
        _document = document;
        _relationshipId = relationshipId;
    }

    /// <summary>Gets the owning document.</summary>
    public WordDocument Document => _document;

    /// <summary>Gets the attached project's package URI.</summary>
    public string PartUri => EnsureAttached().PartName;

    /// <summary>Gets the project's standard, class and host modules.</summary>
    public IReadOnlyList<WordMacro> Modules { get { EnsureAttached(); return _document.Macros; } }

    /// <summary>Reads the attached project bytes subject to the specified maximum size.</summary>
    public byte[] ToBytes(long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
        EnsureAttached();
        return _document.ExtractMacros(maxBytes);
    }

    /// <summary>Saves the attached project bytes to a file.</summary>
    public void Save(string path, long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
        EnsureAttached();
        _document.SaveMacros(path, maxBytes);
    }

    /// <summary>Removes this project from its document.</summary>
    public void Remove() {
        EnsureAttached();
        _document.RemoveMacros();
    }

    private WordPartView EnsureAttached() {
        WordPartView? part = _document.GetVbaPart(out string? id);
        if (part == null || id != _relationshipId)
            throw new InvalidOperationException("The VBA project has been removed or replaced.");
        return part;
    }
}
