using System.Runtime.CompilerServices;

namespace OfficeIMO.Drawing;

/// <summary>
/// The bytes of a large picture that are built when the picture is drawn and stay available only while the garbage collector has no
/// use for their memory, so a drawing with many such pictures never holds them all.
/// </summary>
internal sealed class OfficeDeferredImageBytes {
    private static readonly ConditionalWeakTable<byte[], OfficeDeferredImageBytes> Handles = new();

    private readonly object _gate = new();
    private readonly WeakReference<byte[]?> _bytes = new(null);
    private readonly Func<byte[]> _build;
    private bool _wasBuilt;
    private byte[]? _kept;

    internal OfficeDeferredImageBytes(Func<byte[]> build) {
        _build = build;
        Handles.Add(Handle, this);
    }

    /// <summary>
    /// Stands for the bytes where a picture is added to a drawing without copying its data. <see cref="OfficeDrawingImage"/> finds
    /// the deferred bytes by this array, whose content means nothing.
    /// </summary>
    internal byte[] Handle { get; } = new byte[1];

    internal static OfficeDeferredImageBytes? Find(byte[] handle) =>
        Handles.TryGetValue(handle, out OfficeDeferredImageBytes? deferred) ? deferred : null;

    internal byte[] GetBytes() {
        lock (_gate) {
            if (_kept != null) return _kept;
            if (_bytes.TryGetTarget(out byte[]? bytes) && bytes != null) return bytes;
            bytes = _build();
            _bytes.SetTarget(bytes);
            // A picture that is drawn again and again is built twice at most.
            if (_wasBuilt) _kept = bytes;
            _wasBuilt = true;
            return bytes;
        }
    }
}
