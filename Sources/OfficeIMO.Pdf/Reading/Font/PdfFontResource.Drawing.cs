namespace OfficeIMO.Pdf;

internal sealed partial class PdfFontResource {
    private DeferredDrawing? _deferredDrawing;
    private Lazy<string?[]?>? _builtinEncoding;

    internal bool HasDeferredDrawing => _deferredDrawing is { Resolved: null } deferred && deferred.IsActive;
    internal bool HasBuiltinEncoding => _builtinEncoding != null;
    internal string?[]? BuiltinEncoding => _builtinEncoding?.Value;
    internal Lazy<string?[]?>? BuiltinEncodingSource => _builtinEncoding;
    internal PdfFontResource? RetainedDrawingResource => _deferredDrawing?.Resolved;

    /// <summary>
    /// Defers drawing work until a drawing caller resolves it. With <paramref name="resolvesOnRead"/>, reading
    /// the embedded program, drawing program or drawing family also resolves it, so those reads return what
    /// eager construction would have returned.
    /// </summary>
    internal PdfFontResource WithDeferredDrawing(Func<CancellationToken, PdfFontResource> factory, bool resolvesOnRead = false) {
        var copy = new PdfFontResource(ResourceName, this);
        copy._deferredDrawing = new DeferredDrawing(factory, resolvesOnRead);
        return copy;
    }

    /// <summary>
    /// Defers drawing work that depends on an embedded program decoded on first read. A program that decodes
    /// resolves on read, as with <see cref="WithDeferredDrawing(Func{CancellationToken, PdfFontResource}, bool)"/>.
    /// One that does not leaves drawing work only when <paramref name="hasOtherProgram"/> says the font has
    /// another program to draw with; otherwise the font behaves as one with no deferred drawing at all.
    /// </summary>
    internal PdfFontResource WithDeferredDrawing(Func<CancellationToken, PdfFontResource> factory,
        PdfEmbeddedTrueTypeProgramSource program, bool hasOtherProgram) {
        var copy = new PdfFontResource(ResourceName, this);
        copy._deferredDrawing = new DeferredDrawing(factory, program, hasOtherProgram);
        return copy;
    }

    private PdfFontResource? ResolvedOnRead =>
        _deferredDrawing is { ResolvesOnRead: true } deferred ? deferred.Get(CancellationToken.None) : null;

    internal void SetBuiltinEncoding(Func<string?[]?> factory) => _builtinEncoding = new Lazy<string?[]?>(factory);

    internal void ObserveDrawingResolution(Action<PdfFontResource> resolved) {
        if (_deferredDrawing != null) _deferredDrawing.OnResolved = resolved;
    }

    /// <summary>Materializes outlines only for drawing. Aliases share successful work; failed operations can retry.</summary>
    internal PdfFontResource ForDrawing(CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfFontResource resolved = this;
        if (_deferredDrawing is DeferredDrawing deferred) {
            if (deferred.IsActive) resolved = deferred.Get(cancellationToken);
            else deferred.Retire();
        }
        return resolved.WithResourceName(ResourceName);
    }

    private sealed class DeferredDrawing {
        private readonly object _sync = new();
        private Func<CancellationToken, PdfFontResource>? _factory;
        private PdfFontResource? _resolved;
        private readonly bool _resolvesOnRead;
        private readonly PdfEmbeddedTrueTypeProgramSource? _program;
        private readonly bool _hasOtherProgram;
        internal Action<PdfFontResource>? OnResolved { get; set; }
        internal PdfFontResource? Resolved => Volatile.Read(ref _resolved);
        internal DeferredDrawing(Func<CancellationToken, PdfFontResource> factory, bool resolvesOnRead) {
            _factory = factory;
            _resolvesOnRead = resolvesOnRead;
        }

        internal DeferredDrawing(Func<CancellationToken, PdfFontResource> factory, PdfEmbeddedTrueTypeProgramSource program,
            bool hasOtherProgram) {
            _factory = factory;
            _program = program;
            _hasOtherProgram = hasOtherProgram;
        }

        // These decode a pending program: the answer depends on whether it decodes.
        internal bool ResolvesOnRead => _program == null ? _resolvesOnRead : _program.Program != null;
        internal bool IsActive => _program == null || _hasOtherProgram || _program.Program != null;

        /// <summary>
        /// Drops the factory and observer once the program is known not to load and the font has nothing else to
        /// draw with: that answer cannot change, and a font kept by a text span should not keep them.
        /// </summary>
        internal void Retire() {
            lock (_sync) {
                _factory = null;
                OnResolved = null;
            }
        }

        internal PdfFontResource Get(CancellationToken cancellationToken) {
            lock (_sync) {
                cancellationToken.ThrowIfCancellationRequested();
                if (_resolved != null) return _resolved;
                PdfFontResource resolved = _factory!(cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                // Publish before notifying: a decode notification that runs late, on another thread, then
                // estimates from the resolved resource too and cannot replace the drawing charge with a smaller one.
                Volatile.Write(ref _resolved, resolved);
                _factory = null;
                Action<PdfFontResource>? resolvedObserver = OnResolved;
                OnResolved = null;
                // Cache admission uses a nonforcing snapshot and may evict the owning metadata
                // entry when the materialized program exceeds the document's retention budget.
                resolvedObserver?.Invoke(resolved);
                return resolved;
            }
        }
    }
}
