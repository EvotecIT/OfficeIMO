using System.Globalization;
using System.IO.Compression;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

/// <summary>The members of one object stream, collected in file order and written as one compressed stream object.</summary>
internal sealed class PdfObjectStreamPack {
    private const int MaximumMembers = 100;
    private const long MaximumMemberBytes = 1024L * 1024L;

    /// <summary>
    /// The largest decoded size of a stream written here: members below the limit, the member that reaches it and the header.
    /// </summary>
    internal const int DecodedBytesAllowance = (int)(2L * MaximumMemberBytes) + 4096;
    private const byte Separator = (byte)'\n';

    private readonly List<(int ObjectNumber, byte[] Serialized)> _members = new();
    private long _memberBytes;

    internal int Count => _members.Count;
    internal bool IsFull => IsFullAt(_members.Count, _memberBytes);

    /// <summary>A larger object is written on its own, which keeps every object stream within <see cref="DecodedBytesAllowance"/>.</summary>
    internal static bool CanHold(long serializedBytes) => serializedBytes <= MaximumMemberBytes;

    /// <summary>Bounds both the member count and the serialized bytes that wait for the stream to be written.</summary>
    internal static bool IsFullAt(int memberCount, long memberBytes) => memberCount >= MaximumMembers || memberBytes >= MaximumMemberBytes;

    /// <summary>Adds an object in its serialized "N 0 obj ... endobj" envelope.</summary>
    internal void Add(int objectNumber, byte[] serialized) {
        _members.Add((objectNumber, serialized));
        _memberBytes += serialized.LongLength;
    }

    internal int GetObjectNumber(int index) => _members[index].ObjectNumber;

    /// <summary>Serializes the members as the stream object <paramref name="objectNumber"/> and empties the pack.</summary>
    internal byte[][] TakeStreamObject(int objectNumber, CancellationToken cancellationToken) {
        byte[] content = TakeContent(out int count, out int first, cancellationToken);
        string dictionary = "<< /Type /ObjStm /N " + count.ToString(CultureInfo.InvariantCulture) +
            " /First " + first.ToString(CultureInfo.InvariantCulture) +
            " /Filter /FlateDecode /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>";
        return PdfObjectBytes.CreateStreamObjectSegments(objectNumber, dictionary, content);
    }

    /// <summary>Returns the members as an object stream that is still to be encrypted, and empties the pack.</summary>
    internal PdfStream TakeStream(CancellationToken cancellationToken) {
        byte[] content = TakeContent(out int count, out int first, cancellationToken);
        var dictionary = new PdfDictionary();
        dictionary.Items["Type"] = new PdfName("ObjStm");
        dictionary.Items["N"] = new PdfNumber(count);
        dictionary.Items["First"] = new PdfNumber(first);
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        return new PdfStream(dictionary, content);
    }

    private byte[] TakeContent(out int count, out int first, CancellationToken cancellationToken) {
        var bodies = new List<ArraySegment<byte>>(_members.Count);
        var header = new StringBuilder(_members.Count * 10);
        long offset = 0L;
        foreach ((int memberNumber, byte[] serialized) in _members) {
            cancellationToken.ThrowIfCancellationRequested();
            ArraySegment<byte> body = PdfObjectBytes.GetBody(memberNumber, serialized);
            bodies.Add(body);
            header.Append(memberNumber.ToString(CultureInfo.InvariantCulture)).Append(' ')
                .Append(offset.ToString(CultureInfo.InvariantCulture)).Append(' ');
            offset = checked(offset + body.Count + 1L);
        }
        header.Append('\n');
        byte[] headerBytes = PdfEncoding.Latin1GetBytes(header.ToString());
        byte[] content = Compress(headerBytes, bodies, cancellationToken);
        count = _members.Count;
        first = headerBytes.Length;
        _members.Clear();
        _memberBytes = 0L;
        return content;
    }

    private static byte[] Compress(byte[] header, List<ArraySegment<byte>> bodies, CancellationToken cancellationToken) {
        using var compressed = new MemoryStream();
        compressed.WriteByte(0x78);
        compressed.WriteByte(0x9C);
        uint adler = 1U;
        var separator = new ArraySegment<byte>(new[] { Separator });
        using (var deflate = new DeflateStream(compressed, CompressionLevel.Optimal, leaveOpen: true)) {
            Write(deflate, new ArraySegment<byte>(header), ref adler, cancellationToken);
            foreach (ArraySegment<byte> body in bodies) {
                Write(deflate, body, ref adler, cancellationToken);
                Write(deflate, separator, ref adler, cancellationToken);
            }
        }
        for (int shift = 24; shift >= 0; shift -= 8) compressed.WriteByte((byte)(adler >> shift));
        return compressed.ToArray();
    }

    private static void Write(DeflateStream destination, ArraySegment<byte> bytes, ref uint adler, CancellationToken cancellationToken) {
        const int chunkSize = 64 * 1024;
        for (int offset = 0; offset < bytes.Count; offset += chunkSize) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(chunkSize, bytes.Count - offset);
            destination.Write(bytes.Array!, bytes.Offset + offset, count);
            adler = OfficeAdler32.Append(adler, bytes.Array!, bytes.Offset + offset, count);
        }
    }
}
