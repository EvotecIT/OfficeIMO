using OfficeIMO.Epub;

namespace OfficeIMO.Reader.Epub;

/// <summary>Options for the EPUB handler registered by <see cref="OfficeDocumentReaderBuilderEpubExtensions.AddEpubHandler"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderEpubOptions {
    /// <summary>
    /// The engine's EPUB load options: package, chapter, navigation and resource limits. Without them the engine
    /// defaults apply.
    /// </summary>
    public EpubLoadOptions? LoadOptions { get; set; }
}
