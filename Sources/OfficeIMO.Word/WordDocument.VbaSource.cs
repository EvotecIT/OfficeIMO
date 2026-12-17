using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Reads a detached, editable native VBA project; returns null when no project exists.</summary>
    public OfficeVbaProject? ReadVbaProject(OfficeVbaReadOptions? options = null) {
        options ??= new OfficeVbaReadOptions();
        OfficeVbaProject.ValidateLimits(options.MaxProjectBytes, options.MaxExpandedBytes);
        WordPartView? part = GetVbaPart(out _);
        return part == null ? null : OfficeVbaProject.Load(ReadVbaPart(part, options.MaxProjectBytes), options);
    }

    /// <summary>Applies a native source project while preserving Word's VBA data and requiring explicit signature removal.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetVbaProject(OfficeVbaProject project, OfficeVbaEditOptions? options = null) {
        ArgumentNullException.ThrowIfNull(project);
        options ??= new OfficeVbaEditOptions();
        if (project.Modules.Any(module => module.Kind == OfficeVbaModuleKind.Document
            && !(OfficeIMO.Core.Internal.OfficeVbaText.GetBaseIdentity(module.Source) is string identity
                && identity.StartsWith("1Normal.", StringComparison.OrdinalIgnoreCase)
                && identity.Length > "1Normal.".Length))) {
            throw new ArgumentException("A Word document module requires a non-empty 1Normal. base identity.", nameof(project));
        }
        byte[] bytes = project.Write(options).GetBytes();
        if (!project.Modules.Any(module => module.Kind == OfficeVbaModuleKind.Document)) {
            // A newly authored host-neutral project needs Word's document class to be loadable.
            // Prepare a detached copy so applying it does not mutate the caller's project model.
            OfficeVbaProject prepared = OfficeVbaProject.Load(bytes, new OfficeVbaReadOptions {
                MaxProjectBytes = options.MaxProjectBytes, MaxExpandedBytes = options.MaxExpandedBytes
            });
            prepared.AddDocumentModuleWithIdentity("ThisDocument", "Attribute VB_TemplateDerived = True\r\n", "1Normal.ThisDocument");
            bytes = prepared.Write(options).GetBytes();
        }
        UpdateVbaBinary(bytes, options, ensureVbaData: true);
    }
}
