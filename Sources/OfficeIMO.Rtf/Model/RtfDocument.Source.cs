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

    /// <summary>Loss-preserving syntax tree of the source, or null for a document created in memory.</summary>
    public RtfSyntaxTree? SyntaxTree => _syntaxTree;

    /// <summary>Parser and binder diagnostics from reading the source. Empty for a document created in memory.</summary>
    public IReadOnlyList<RtfDiagnostic> Diagnostics => _readDiagnostics;

    /// <summary>Gets whether the document retained the exact original source bytes.</summary>
    public bool HasOriginalBytes => _originalBytes != null;

    /// <summary>Gets whether <see cref="ToBytesLossless"/> can return bytes without character transcoding.</summary>
    public bool CanWriteLosslessBytes => _originalBytes != null || (_syntaxTree != null && RtfBytePreservingEncoding.CanEncode(ToRtfLossless()));

    internal RtfDocument AttachSource(RtfSyntaxTree syntaxTree, IReadOnlyList<RtfDiagnostic> diagnostics) {
        _syntaxTree = syntaxTree ?? throw new ArgumentNullException(nameof(syntaxTree));
        _readDiagnostics = diagnostics ?? Array.Empty<RtfDiagnostic>();
        return this;
    }

    internal RtfDocument AttachOwnedOriginalBytes(byte[] bytes) {
        _originalBytes = bytes ?? throw new ArgumentNullException(nameof(bytes));
        return this;
    }

    private RtfSyntaxTree RequireSyntaxTree() => _syntaxTree
        ?? throw new InvalidOperationException("The document was created in memory, so it has no original RTF source. Use Save or ToRtf.");

    /// <summary>Serializes the original syntax tree without semantic normalization.</summary>
    /// <exception cref="InvalidOperationException">The document was not read from RTF.</exception>
    public string ToRtfLossless() => RequireSyntaxTree().ToRtf();

    /// <summary>Serializes the original syntax tree to source-preserving bytes without semantic normalization.</summary>
    /// <exception cref="InvalidOperationException">The document was not read from RTF.</exception>
    public byte[] ToBytesLossless() => _originalBytes != null
        ? (byte[])_originalBytes.Clone()
        : RtfBytePreservingEncoding.ToBytes(ToRtfLossless());

    /// <summary>Attempts to return source-preserving bytes without throwing for character-only input.</summary>
    /// <exception cref="InvalidOperationException">The document was not read from RTF.</exception>
    public bool TryGetLosslessBytes(out byte[] bytes) {
        if (_originalBytes != null) {
            bytes = (byte[])_originalBytes.Clone();
            return true;
        }
        string rtf = ToRtfLossless();
        if (!RtfBytePreservingEncoding.CanEncode(rtf)) {
            bytes = Array.Empty<byte>();
            return false;
        }
        bytes = RtfBytePreservingEncoding.ToBytes(rtf);
        return true;
    }

    /// <summary>Creates an editor for targeted syntax-preserving changes to the original source.</summary>
    /// <exception cref="InvalidOperationException">The document was not read from RTF.</exception>
    public RtfLosslessEditor EditLossless() => new RtfLosslessEditor(RequireSyntaxTree());

    /// <summary>Saves the original RTF source to a file without semantic normalization.</summary>
    /// <exception cref="InvalidOperationException">The document was not read from RTF.</exception>
    public void SaveLossless(string path) {
        ArgumentNullException.ThrowIfNull(path);
        OfficeIMO.Core.Internal.OfficeFileCommit.WriteAllBytes(path, ToBytesLossless());
    }

    /// <summary>Saves the original RTF source to a stream without semantic normalization.</summary>
    /// <exception cref="InvalidOperationException">The document was not read from RTF.</exception>
    public void SaveLossless(Stream stream) {
        ArgumentNullException.ThrowIfNull(stream);
        OfficeIMO.Core.Internal.OfficeStreamWriter.WriteAllBytes(stream, ToBytesLossless());
    }

    /// <summary>Asynchronously saves the original RTF source to a file without semantic normalization.</summary>
    /// <exception cref="InvalidOperationException">The document was not read from RTF.</exception>
    public Task SaveLosslessAsync(string path, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        return OfficeIMO.Core.Internal.OfficeFileCommit.WriteAllBytesAsync(path, ToBytesLossless(), cancellationToken: cancellationToken);
    }

    /// <summary>Asynchronously saves the original RTF source to a stream without semantic normalization.</summary>
    /// <exception cref="InvalidOperationException">The document was not read from RTF.</exception>
    public Task SaveLosslessAsync(Stream stream, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        return OfficeIMO.Core.Internal.OfficeStreamWriter.WriteAllBytesAsync(stream, ToBytesLossless(), cancellationToken);
    }
}
