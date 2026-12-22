using System.Collections;
using System.Security.Cryptography;

namespace OfficeIMO.Pdf;

/// <summary>
/// Serialized objects with the packable ones moved into object streams that are numbered after them. A packed object
/// reads as an empty array, and an object stream is built when it is read, so no second copy of the objects is held.
/// </summary>
internal sealed class PdfPackedObjectList : IReadOnlyList<byte[]> {
    private readonly IReadOnlyList<byte[]> _source;
    private readonly CancellationToken _cancellationToken;
    private readonly List<List<int>> _streams = new();
    private readonly bool[] _packed;

    internal PdfPackedObjectList(IReadOnlyList<byte[]> source, int catalogId, CancellationToken cancellationToken) {
        _source = source;
        _cancellationToken = cancellationToken;
        _packed = new bool[source.Count];
        var store = source as PdfObjectStore;
        List<int>? members = null;
        long memberBytes = 0L;
        for (int index = 0; index < source.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            long length = store?.GetLength(index) ?? source[index].LongLength;
            if (index + 1 == catalogId || !PdfObjectStreamPack.CanHold(length) || (store?.IsStream(index) ?? PdfObjectBytes.IsStreamObject(source[index]))) continue;
            if (members == null || PdfObjectStreamPack.IsFullAt(members.Count, memberBytes)) {
                members = new List<int>();
                memberBytes = 0L;
                _streams.Add(members);
            }
            members.Add(index + 1);
            memberBytes += length;
            _packed[index] = true;
        }
    }

    public int Count => _packed.Length + _streams.Count;

    public byte[] this[int index] {
        get {
            if (index >= _packed.Length) return PdfObjectBytes.Concat(BuildStreamObject(index));
            return _packed[index] ? Array.Empty<byte>() : _source[index];
        }
    }

    /// <summary>Writes the object to the destination and returns its length, which is zero for a packed object.</summary>
    internal long CopyTo(int index, Stream destination, HashAlgorithm? hash, CancellationToken cancellationToken) {
        if (index >= _packed.Length) {
            long length = 0L;
            foreach (byte[] segment in BuildStreamObject(index)) {
                PdfFileAssembler.WriteBytesCancellable(destination, segment, cancellationToken, hash);
                length += segment.LongLength;
            }
            return length;
        }
        return _packed[index] ? 0L : PdfFileAssembler.CopyObject(_source, index, destination, hash, cancellationToken);
    }

    internal void AddMembersTo(PdfXrefStreamTable table) {
        for (int stream = 0; stream < _streams.Count; stream++) {
            for (int index = 0; index < _streams[stream].Count; index++) {
                table.SetMember(_streams[stream][index], _packed.Length + stream + 1, index);
            }
        }
    }

    public IEnumerator<byte[]> GetEnumerator() {
        for (int index = 0; index < Count; index++) yield return this[index];
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    private byte[][] BuildStreamObject(int index) {
        var pack = new PdfObjectStreamPack();
        foreach (int objectNumber in _streams[index - _packed.Length]) pack.Add(objectNumber, _source[objectNumber - 1]);
        return pack.TakeStreamObject(index + 1, _cancellationToken);
    }
}
