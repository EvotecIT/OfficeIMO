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
    /// <returns>The save report.</returns>
    public OfficeConversionReport Save(string path, long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
        var saved = new OfficeSaveReport("VBA project");
        OfficeFileCommit.WriteAllBytes(path, ToBytes(maxBytes));
        return saved.ToPath(path, 1);
    }

    /// <summary>Removes one standard or class module from this project.</summary>
    /// <param name="name">Module name, compared case-insensitively.</param>
    /// <returns>True when the module was removed; false when the project has no module with that name.</returns>
    /// <remarks>Removing the last module removes the project. Projects whose module directory cannot be decoded keep
    /// their other streams unchanged and lose only the named module stream.</remarks>
    /// <exception cref="NotSupportedException">The named module belongs to the host document or a designer.</exception>
    /// <exception cref="InvalidOperationException">The project is signed; changing it requires explicit signature removal.</exception>
    public bool RemoveModule(string name) {
        ArgumentException.ThrowIfNullOrEmpty(name);
        byte[] data = WordDocument.ReadVbaPart(EnsureAttached(), OfficeVbaProjectInfo.DefaultMaxProjectBytes);
        if (!OfficeCompoundFileReader.TryRead(data, out OfficeCompoundFile? compound, out string? error) || compound == null)
            throw new InvalidDataException(error ?? "The VBA project is not a valid compound file.");
        byte[] changed;
        int remaining;
        if (OfficeVbaProjectInspector.TryReadDirectory(compound, out _)) {
            OfficeVbaProject project = OfficeVbaProject.Load(data);
            if (!project.Modules.Any(module => module.Name.Equals(name, StringComparison.OrdinalIgnoreCase))) return false;
            project.DeleteModule(name);
            changed = project.Write().GetBytes();
            remaining = project.Modules.Count;
        } else {
            // A project whose directory cannot be decoded is edited as opaque streams: only the named module stream goes.
            string? target = compound.Entries.FirstOrDefault(entry => entry.IsStream
                && entry.Path.Equals("VBA/" + name, StringComparison.OrdinalIgnoreCase))?.Path;
            if (target == null || !OfficeVbaProjectInspector.GetModuleNames(data).Contains(name, StringComparer.OrdinalIgnoreCase)) return false;
            changed = OfficeOutputLimit.ForContent("The VBA project exceeds its byte limit.", () =>
                OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]>(), new[] { target }, OfficeVbaProjectInfo.DefaultMaxProjectBytes));
            remaining = OfficeVbaProjectInspector.GetModuleNames(changed).Count;
        }
        _document.UpdateVbaBinary(remaining == 0 ? null : changed, new OfficeVbaEditOptions());
        return true;
    }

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
