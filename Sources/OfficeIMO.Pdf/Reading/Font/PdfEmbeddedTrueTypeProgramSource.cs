namespace OfficeIMO.Pdf;

/// <summary>
/// An embedded TrueType or OpenType program that is decoded the first time something needs it: drawing, a font
/// family identity, or composite text that ToUnicode does not cover. Plain text extraction usually never does.
/// </summary>
/// <remarks>
/// The source decodes from its own copy of the encoded program, so a font kept by a text span after its document
/// is released reads the same program and keeps nothing of the document alive. Concurrent readers share a single
/// decode, and the encoded copy is released once it has run.
/// </remarks>
internal sealed class PdfEmbeddedTrueTypeProgramSource {
    private readonly Lazy<DecodedProgram> _decoded;
    private readonly long _encodedBytes;
    private Action? _onDecoded;

    internal PdfEmbeddedTrueTypeProgramSource(Func<DecodedProgram> decode, long encodedBytes = 0) {
        _decoded = new Lazy<DecodedProgram>(decode, LazyThreadSafetyMode.ExecutionAndPublication);
        _encodedBytes = encodedBytes;
    }

    /// <summary>A program that was decoded while the font was created; retention accounting sees it straight away.</summary>
    internal PdfEmbeddedTrueTypeProgramSource(DecodedProgram decoded) : this(() => decoded) => _ = _decoded.Value;

    /// <summary>The decoded program, including a CIDFontType2 program that does not load on its own.</summary>
    internal byte[]? Program => Decoded.Program;

    /// <summary>The decoded program when it loads as a font, otherwise null.</summary>
    internal byte[]? LoadingProgram => Decoded is { Loads: true } decoded ? decoded.Program : null;

    /// <summary><see cref="LoadingProgram"/> when the program is already decoded, without decoding it.</summary>
    internal byte[]? DecodedLoadingProgram =>
        _decoded.IsValueCreated && _decoded.Value.Loads ? _decoded.Value.Program : null;

    /// <summary>The program when it is already decoded, whether or not it loads on its own, without decoding it.</summary>
    internal byte[]? DecodedAnyProgram => _decoded.IsValueCreated ? _decoded.Value.Program : null;

    /// <summary>The encoded copy held until the program is decoded, for retention accounting.</summary>
    internal long PendingEncodedBytes => _decoded.IsValueCreated ? 0 : _encodedBytes;

    /// <summary>
    /// Runs <paramref name="decoded"/> once, after the program is decoded, so retention accounting can charge the
    /// decoded size whichever reader decodes it. It runs at once when the program is already decoded.
    /// </summary>
    internal void ObserveDecoded(Action decoded) {
        Volatile.Write(ref _onDecoded, decoded);
        if (_decoded.IsValueCreated) Interlocked.Exchange(ref _onDecoded, null)?.Invoke();
    }

    private DecodedProgram Decoded {
        get {
            DecodedProgram decoded = _decoded.Value;
            if (Volatile.Read(ref _onDecoded) != null) Interlocked.Exchange(ref _onDecoded, null)?.Invoke();
            return decoded;
        }
    }

    internal sealed class DecodedProgram {
        internal static readonly DecodedProgram None = new(null, false);

        internal DecodedProgram(byte[]? program, bool loads) {
            Program = program;
            Loads = loads;
        }

        internal byte[]? Program { get; }
        internal bool Loads { get; }
    }
}
