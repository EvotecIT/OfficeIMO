using System.Collections;
using System.Globalization;
using System.Security.Cryptography;

namespace OfficeIMO.Pdf;

/// <summary>
/// Writes completed indirect objects once while retaining only xref offsets and materialization state. In the object-stream
/// form the objects of one unfinished object stream wait as well.
/// </summary>
internal sealed class PdfForwardOnlyObjectStore : IPdfObjectStore {
    private readonly Stream _destination;
    private readonly HashAlgorithm _fileIdHash;
    private readonly CancellationToken _cancellationToken;
    private readonly List<long> _offsets = new();
    private readonly List<bool> _materialized = new();
    private readonly PdfObjectStreamPack? _pack;
    private readonly PdfXrefStreamTable? _xrefStream;
    private long _written;
    private long _largestSerializedObjectBytes;
    private bool _completed;
    private bool _disposed;

    internal PdfForwardOnlyObjectStore(
        Stream destination,
        PdfFileVersion fileVersion,
        PdfFileForm form = PdfFileForm.ClassicTable,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(destination, nameof(destination));
        if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
        _destination = destination;
        _cancellationToken = cancellationToken;
        if (form != PdfFileForm.ClassicTable) _xrefStream = new PdfXrefStreamTable();
        if (form == PdfFileForm.ObjectStreams) _pack = new PdfObjectStreamPack();
        _fileIdHash = SHA256.Create();
        byte[] header = PdfEncoding.Latin1GetBytes(
            "%PDF-" + PdfFileAssembler.GetHeaderVersion(fileVersion) + "\n%\u00e2\u00e3\u00cf\u00d3\n");
        WriteSegment(header);
    }

    internal long LargestSerializedObjectBytes => _largestSerializedObjectBytes;
    internal long BytesWritten => _written;
    public int Count => _materialized.Count;
    public bool IsReadOnly => false;
    public PdfVisualResourceCache VisualResources { get; } = new();

    public byte[] this[int index] {
        get => throw new NotSupportedException("Forward-only PDF objects cannot be read after emission.");
        set {
            ThrowIfUnavailable();
            Guard.NotNull(value, nameof(value));
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, Count);
            if (_materialized[index]) {
                throw new InvalidOperationException("A forward-only PDF object cannot be emitted more than once.");
            }
            EmitObject(index, new[] { value }, value.LongLength);
        }
    }

    internal int Reserve() {
        ThrowIfUnavailable();
        _offsets.Add(0L);
        _materialized.Add(false);
        return Count;
    }

    public void Add(byte[] item) {
        Guard.NotNull(item, nameof(item));
        EmitObject(Reserve() - 1, new[] { item }, item.LongLength);
    }

    /// <summary>Adds an object that is always written on its own, such as the document catalog.</summary>
    internal void AddUnpacked(byte[] item) {
        Guard.NotNull(item, nameof(item));
        WriteObject(Reserve() - 1, new[] { item }, item.LongLength);
    }

    internal void AddSegments(params byte[][] segments) {
        ThrowIfUnavailable();
        Guard.NotNull(segments, nameof(segments));
        long length = 0L;
        for (int index = 0; index < segments.Length; index++) {
            Guard.NotNull(segments[index], nameof(segments));
            length = AddWithoutOverflow(length, segments[index].LongLength);
        }

        EmitObject(Reserve() - 1, segments, length);
    }

    internal long Complete(int catalogId, int infoId, string? trailerIdEntry = null) {
        ThrowIfUnavailable();
        _cancellationToken.ThrowIfCancellationRequested();
        for (int index = 0; index < _materialized.Count; index++) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (!_materialized[index]) {
                throw new InvalidOperationException(
                    "PDF object " + (index + 1).ToString(CultureInfo.InvariantCulture) +
                    " was reserved but never materialized.");
            }
        }

        if (_pack is { Count: > 0 }) WritePack(_pack);
        _fileIdHash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
        byte[] fullHash = _fileIdHash.Hash ?? throw new InvalidOperationException("Unable to calculate the PDF trailer file identifier.");
        var fileId = new byte[16];
        Buffer.BlockCopy(fullHash, 0, fileId, 0, fileId.Length);

        byte[] trailerBytes;
        if (_xrefStream != null) {
            string trailerEntries = PdfFileAssembler.BuildTrailerEntries(encryptionAssembly: null, fileId, trailerIdEntry, permanentFileId: null);
            trailerBytes = _xrefStream.BuildFileEnd(_written, catalogId, infoId, trailerEntries, _cancellationToken);
        } else {
            var offsets = new List<long>(_offsets.Count + 1) { 0L };
            for (int index = 0; index < _offsets.Count; index++) {
                _cancellationToken.ThrowIfCancellationRequested();
                offsets.Add(_offsets[index]);
            }
            trailerBytes = PdfFileAssembler.BuildTrailerBytes(
                offsets, catalogId, infoId, _written, encryptionAssembly: null, fileId,
                trailerIdEntry, permanentFileId: null, _cancellationToken);
        }
        PdfFileAssembler.WriteBytesCancellable(_destination, trailerBytes, _cancellationToken);
        _written += trailerBytes.LongLength;
        _completed = true;
        return _written;
    }

    public void Clear() => throw new NotSupportedException("Forward-only PDF objects cannot be cleared.");
    public bool Contains(byte[] item) => false;
    public void CopyTo(byte[][] array, int arrayIndex) => throw new NotSupportedException("Forward-only PDF objects cannot be copied.");
    public IEnumerator<byte[]> GetEnumerator() => throw new NotSupportedException("Forward-only PDF objects cannot be enumerated.");
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    public int IndexOf(byte[] item) => -1;
    public void Insert(int index, byte[] item) => throw new NotSupportedException("Forward-only PDF objects are append-only.");
    public bool Remove(byte[] item) => throw new NotSupportedException("Forward-only PDF objects cannot be removed.");
    public void RemoveAt(int index) => throw new NotSupportedException("Forward-only PDF objects cannot be removed.");

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        _fileIdHash.Dispose();
        _offsets.Clear();
        _materialized.Clear();
    }

    private void EmitObject(int index, byte[][] segments, long length) {
        if (_pack == null || !PdfObjectStreamPack.CanHold(length) || PdfObjectBytes.IsStreamObject(segments)) {
            WriteObject(index, segments, length);
            return;
        }

        _pack.Add(index + 1, segments.Length == 1 ? segments[0] : PdfObjectBytes.Concat(segments));
        _materialized[index] = true;
        _largestSerializedObjectBytes = Math.Max(_largestSerializedObjectBytes, length);
        if (_pack.IsFull) WritePack(_pack);
    }

    // The object stream takes the next free number, after every object that is already added or reserved.
    private void WritePack(PdfObjectStreamPack pack) {
        int objectStreamNumber = Reserve();
        for (int index = 0; index < pack.Count; index++) _xrefStream!.SetMember(pack.GetObjectNumber(index), objectStreamNumber, index);
        byte[][] segments = pack.TakeStreamObject(objectStreamNumber, _cancellationToken);
        WriteObject(objectStreamNumber - 1, segments, segments.Sum(static segment => segment.LongLength));
    }

    private void WriteObject(int index, byte[][] segments, long length) {
        _cancellationToken.ThrowIfCancellationRequested();
        _offsets[index] = _written;
        _xrefStream?.SetOffset(index + 1, _written);
        for (int segmentIndex = 0; segmentIndex < segments.Length; segmentIndex++) {
            WriteSegment(segments[segmentIndex]);
        }
        _materialized[index] = true;
        _largestSerializedObjectBytes = Math.Max(_largestSerializedObjectBytes, length);
    }

    private void WriteSegment(byte[] bytes) {
        _cancellationToken.ThrowIfCancellationRequested();
        PdfFileAssembler.WriteBytesCancellable(_destination, bytes, _cancellationToken, _fileIdHash);
        _written += bytes.LongLength;
    }

    #pragma warning disable CA1513 // Newer helper is unavailable on netstandard2.0 and net472.
    private void ThrowIfUnavailable() {
        if (_disposed) throw new ObjectDisposedException(nameof(PdfForwardOnlyObjectStore));
        if (_completed) throw new InvalidOperationException("Forward-only PDF serialization is already complete.");
        _cancellationToken.ThrowIfCancellationRequested();
    }
    #pragma warning restore CA1513

    private static long AddWithoutOverflow(long left, long right) =>
        left > long.MaxValue - right ? long.MaxValue : left + right;
}
