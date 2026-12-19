using OfficeIMO.Core.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Reads the VBA project as a detached, editable model; returns null when the document has none. Reading never executes macro code.</summary>
    public OfficeVbaProject? GetVbaProject(OfficeVbaReadOptions? options = null) {
        options ??= new OfficeVbaReadOptions();
        OfficeVbaProject.ValidateLimits(options.MaxProjectBytes, options.MaxExpandedBytes);
        WordPartView? part = GetVbaPart(out _);
        return part == null ? null : OfficeVbaProject.Load(OfficeInvalidFile.ReadLimited("vba",
            () => ReadVbaPart(part, options.MaxProjectBytes), nameof(options.MaxProjectBytes)), options);
    }

    /// <summary>Adds or replaces the VBA project with an edited <see cref="OfficeVbaProject"/>, preserving Word's VBA data.
    /// A signed project is changed only when <see cref="OfficeVbaEditOptions.RemoveSignatures"/> is set.</summary>
    [PowerForge.Fluent.FluentMutator]
    public void SetVbaProject(OfficeVbaProject project, OfficeVbaEditOptions? options = null) {
        ArgumentNullException.ThrowIfNull(project);
        options ??= new OfficeVbaEditOptions();
        if (project.Modules.Any(module => module.Kind == OfficeVbaModuleKind.Document
            && !(OfficeIMO.Core.Internal.OfficeVbaText.GetBaseIdentity(module.Source) is string identity
                && identity.StartsWith("1Normal.", StringComparison.OrdinalIgnoreCase)
                && identity.Length > "1Normal.".Length))) {
            throw new ArgumentException("A Word document module requires a non-empty 1Normal. base identity.", nameof(project));
        }
        byte[] bytes = project.Write(options).ToBytes();
        if (!project.Modules.Any(module => module.Kind == OfficeVbaModuleKind.Document)) {
            // A newly authored host-neutral project needs Word's document class to be loadable.
            // Prepare a detached copy so applying it does not mutate the caller's project model.
            OfficeVbaProject prepared = OfficeVbaProject.Load(bytes, new OfficeVbaReadOptions {
                MaxProjectBytes = options.MaxProjectBytes, MaxExpandedBytes = options.MaxExpandedBytes
            });
            prepared.AddDocumentModuleWithIdentity("ThisDocument", "Attribute VB_TemplateDerived = True\r\n", "1Normal.ThisDocument");
            bytes = prepared.Write(options).ToBytes();
        }
        UpdateVbaBinary(bytes, options, ensureVbaData: true);
    }
}
