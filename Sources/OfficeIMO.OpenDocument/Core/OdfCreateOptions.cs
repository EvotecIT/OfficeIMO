namespace OfficeIMO.OpenDocument;

/// <summary>Settings for a new OpenDocument document.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdfCreateOptions {
    /// <summary>The kind of document to create. The default is a text document.</summary>
    public OdfDocumentKind Kind { get; set; } = OdfDocumentKind.Text;

    internal static OdfDocumentKind Resolve(OdfCreateOptions? options) {
        OdfDocumentKind kind = options?.Kind ?? OdfDocumentKind.Text;
        if (!Enum.IsDefined(typeof(OdfDocumentKind), kind)) throw new ArgumentOutOfRangeException(nameof(Kind), kind, "Unknown OpenDocument kind.");
        return kind;
    }
}
