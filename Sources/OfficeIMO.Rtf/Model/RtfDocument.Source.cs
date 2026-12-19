using OfficeIMO.Rtf.Diagnostics;
using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

/// <content>
/// Keeps the source a document was read from, so its original syntax and bytes can be written back unchanged.
/// </content>
public sealed partial class RtfDocument {
    private RtfSyntaxTree? _syntaxTree;
    private IReadOnlyList<RtfDiagnostic> _readDiagnostics = Array.Empty<RtfDiagnostic>();
    private byte[]? _originalBytes;
    // The options the document was read with; null for a document created in memory.
    private RtfLoadOptions? _loadOptions;

    /// <summary>Loss-preserving syntax tree of the source, or null for a document created in memory.</summary>
    public RtfSyntaxTree? SyntaxTree => _syntaxTree;

    /// <summary>Parser and binder diagnostics from reading the source. Empty for a document created in memory.</summary>
    public IReadOnlyList<RtfDiagnostic> Diagnostics => _readDiagnostics;

    /// <summary>Gets whether the document retained the exact original source bytes.</summary>
    public bool HasOriginalBytes => _originalBytes != null;

    /// <summary>Gets whether a save with <see cref="RtfSaveOptions.PreserveSource"/> can write the source bytes without character transcoding.</summary>
    public bool CanWriteLosslessBytes => _originalBytes != null || (_syntaxTree != null && RtfBytePreservingEncoding.CanEncode(_syntaxTree.ToRtf()));

    internal RtfDocument AttachSource(RtfSyntaxTree syntaxTree, IReadOnlyList<RtfDiagnostic> diagnostics) {
        _syntaxTree = syntaxTree ?? throw new ArgumentNullException(nameof(syntaxTree));
        _readDiagnostics = diagnostics ?? Array.Empty<RtfDiagnostic>();
        BindColors();
        return this;
    }

    internal RtfDocument AttachOwnedOriginalBytes(byte[] bytes) {
        _originalBytes = bytes ?? throw new ArgumentNullException(nameof(bytes));
        return this;
    }

    private RtfSyntaxTree RequireSyntaxTree() => _syntaxTree
        ?? throw new InvalidOperationException("The document was created in memory, so it has no original RTF source. Save it without PreserveSource.");

    /// <summary>The original RTF text, for a save with <see cref="RtfSaveOptions.PreserveSource"/>.</summary>
    internal string SourceRtf() => RequireSyntaxTree().ToRtf();

    /// <summary>The original RTF bytes, for a save with <see cref="RtfSaveOptions.PreserveSource"/>.</summary>
    internal byte[] SourceBytes() => _originalBytes != null
        ? (byte[])_originalBytes.Clone()
        : RtfBytePreservingEncoding.ToBytes(SourceRtf());

    /// <summary>Creates an editor for targeted syntax-preserving changes to the original source.</summary>
    /// <exception cref="InvalidOperationException">The document was not read from RTF.</exception>
    public RtfLosslessEditor EditLossless() => new RtfLosslessEditor(RequireSyntaxTree());
}
