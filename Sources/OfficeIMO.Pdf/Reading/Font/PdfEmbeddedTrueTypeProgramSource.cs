namespace OfficeIMO.Pdf;

/// <summary>
/// An embedded TrueType or OpenType program that is decoded the first time something needs it: drawing, a font
/// family identity, or composite text that ToUnicode does not cover. Plain text extraction usually never does.
/// </summary>
/// <remarks>
/// A new source reads the encoded program from its document. <see cref="Detach"/> gives it a copy of its own before a
/// font leaves the document, so a font kept by a text span after its document is released reads the same program and
/// keeps nothing of the document alive. Concurrent readers share a single decode, and the encoded program is released
/// once it has run.
/// </remarks>
internal sealed class PdfEmbeddedTrueTypeProgramSource {
    private readonly Lazy<DecodedProgram> _decoded;
    private readonly long _encodedBytes;
    private readonly object _encodedSync = new();
    private PdfStream? _encoded;
    private bool _detached;
    private Action? _onDecoded;

    private PdfEmbeddedTrueTypeProgramSource(Func<DecodedProgram> decode) =>
        _decoded = new Lazy<DecodedProgram>(decode, LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>A program still encoded in its document; <paramref name="decode"/> reads it without other objects.</summary>
    internal PdfEmbeddedTrueTypeProgramSource(PdfStream encoded, Func<PdfStream, DecodedProgram> decode) {
        _encoded = encoded;
        _encodedBytes = encoded.DataLength;
        _decoded = new Lazy<DecodedProgram>(() => {
            PdfStream program;
            lock (_encodedSync) program = _encoded!;
            DecodedProgram decoded = decode(program);
            lock (_encodedSync) _encoded = null;
            return decoded;
        }, LazyThreadSafetyMode.ExecutionAndPublication);
    }

    /// <summary>A program that was decoded while the font was created; retention accounting sees it straight away.</summary>
    internal PdfEmbeddedTrueTypeProgramSource(DecodedProgram decoded) : this(() => decoded) => _ = _decoded.Value;

    /// <summary>Copies a program that is still encoded out of its document. Later calls do nothing.</summary>
    internal void Detach() {
        lock (_encodedSync) {
            if (_detached || _encoded is not PdfStream program) return;
            var copy = new byte[program.DataLength];
            program.CopyDataTo(copy, 0);
            _encoded = new PdfStream(program.Dictionary, copy, program.DecodingFailed, program.DecodingError);
            _detached = true;
        }
    }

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
