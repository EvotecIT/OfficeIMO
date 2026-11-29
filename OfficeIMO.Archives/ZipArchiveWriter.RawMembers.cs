using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

public sealed partial class ZipArchiveWriter {
    private const ushort Zip64Extra = 0x0001;
    private const ushort UnicodePathExtra = 0x7075;
    private byte[] _comment = Array.Empty<byte>();

    internal void SetArchiveComment(byte[] comment) {
        ThrowIfUnavailable();
        _comment = comment;
    }

    internal void CopyRawMember(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord entry, string oldName, string? newName,
        long upperBound, CancellationToken token) {
        ThrowIfUnavailable();
        ZipMemberScheme scheme = ZipEncryption.Describe(entry);
        long dataStart = ZipEncryption.ValidatePayload(source, entry, scheme, out long localEnd);
        if (localEnd > upperBound) throw new InvalidDataException("ZIP local member records overlap.");
        bool isDirectory = oldName.EndsWith("/", StringComparison.Ordinal) || oldName.EndsWith("\\", StringComparison.Ordinal);
        string path = newName ?? oldName;
        path = isDirectory ? _paths.AddDirectory(path.TrimEnd('/', '\\')) + "/" : _paths.Add(path);
        long destinationOffset = _sink.Position;
        byte[] name = newName == null ? entry.NameBytes : Encoding.UTF8.GetBytes(path);
        if (name.Length > ushort.MaxValue) throw new ArgumentException("The ZIP member name exceeds 65,535 UTF-8 bytes.", nameof(newName));

        byte[] central = ReadAt(source, entry.CentralHeaderOffset, entry.CentralHeaderLength, token);
        byte[] newCentral = RebaseCentralHeader(central, name, newName != null, destinationOffset);
        if (newName != null) {
            const int localSize = 30;
            byte[] local = ReadAt(source, entry.LocalHeaderOffset, localSize, token);
            byte[] oldExtra = ReadAt(source, entry.LocalHeaderOffset + localSize + entry.NameBytes.Length, U16(local, 28), token);
            byte[] extra = RewriteExtras(oldExtra, rename: true, zip64Offset: null, zip64Prefix: 0, insertOffset: false);
            Put16(local, 6, (ushort)(U16(local, 6) | 0x0800));
            Put16(local, 26, (ushort)name.Length);
            Put16(local, 28, (ushort)extra.Length);
            _sink.Write(local, 0, local.Length);
            _sink.Write(name, 0, name.Length);
            _sink.Write(extra, 0, extra.Length);
        }

        long start = newName == null ? entry.LocalHeaderOffset : dataStart;
        source.Position = start;
        var buffer = new byte[81920];
        for (long remaining = localEnd - start; remaining > 0;) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, 0, (int)Math.Min(remaining, buffer.Length));
            if (read == 0) throw new InvalidDataException("The ZIP local member ended early.");
            _sink.Write(buffer, 0, read);
            remaining -= read;
        }

        _records.Add(new CentralRecord(name, entry.Flags, entry.CompressionMethod, (entry.DosTime, entry.DosDate), isDirectory, destinationOffset) {
            RawHeader = newCentral
        });
    }

    private static byte[] RebaseCentralHeader(byte[] original, byte[] name, bool rename, long newOffset) {
        const int fixedSize = 46;
        int extraOffset = fixedSize + U16(original, 28);
        int extraSize = U16(original, 30);
        int commentOffset = extraOffset + extraSize;
        bool oldOffset64 = U32(original, 42) == Max32;
        bool offset64 = oldOffset64 || newOffset >= Max32;
        byte[] oldExtra = new byte[extraSize];
        Buffer.BlockCopy(original, extraOffset, oldExtra, 0, extraSize);
        int prefix = (U32(original, 24) == Max32 ? 8 : 0) + (U32(original, 20) == Max32 ? 8 : 0);
        byte[] extra = RewriteExtras(oldExtra, rename, offset64 ? newOffset : null, prefix, insertOffset: !oldOffset64);
        if (extra.Length > ushort.MaxValue) throw new InvalidDataException("The rebased ZIP extra field exceeds its format size.");
        if (offset64 && U16(original, 6) < 45) Put16(original, 6, 45);
        if (rename) Put16(original, 8, (ushort)(U16(original, 8) | 0x0800));
        Put16(original, 28, (ushort)name.Length);
        Put16(original, 30, (ushort)extra.Length);
        Put32(original, 42, offset64 ? Max32 : (uint)newOffset);
        int commentLength = original.Length - commentOffset;
        var output = new byte[fixedSize + name.Length + extra.Length + commentLength];
        Buffer.BlockCopy(original, 0, output, 0, fixedSize);
        Buffer.BlockCopy(name, 0, output, fixedSize, name.Length);
        Buffer.BlockCopy(extra, 0, output, fixedSize + name.Length, extra.Length);
        Buffer.BlockCopy(original, commentOffset, output, fixedSize + name.Length + extra.Length, commentLength);
        return output;
    }

    private static byte[] RewriteExtras(byte[] original, bool rename, long? zip64Offset, int zip64Prefix, bool insertOffset) {
        if (!rename && !zip64Offset.HasValue) return original;
        using var output = new MemoryStream(original.Length + 12);
        bool foundZip64 = false;
        for (int field = 0; field < original.Length;) {
            ushort id = U16(original, field);
            int length = U16(original, field + 2);
            int value = field + 4;
            if (zip64Offset.HasValue && id == Zip64Extra) {
                foundZip64 = true;
                if (length < zip64Prefix + (insertOffset ? 0 : 8))
                    throw new InvalidDataException("The ZIP64 extra field is missing a coordinate.");
                int size = length + (insertOffset ? 8 : 0);
                if (size > ushort.MaxValue) throw new InvalidDataException("The ZIP64 extra field exceeds its format size.");
                new LittleEndianWriter().UInt16(id).UInt16((ushort)size).WriteTo(output);
                output.Write(original, value, zip64Prefix);
                new LittleEndianWriter().UInt64((ulong)zip64Offset.Value).WriteTo(output);
                int skip = zip64Prefix + (insertOffset ? 0 : 8);
                output.Write(original, value + skip, length - skip);
            } else if (!rename || id != UnicodePathExtra) {
                output.Write(original, field, length + 4);
            }
            field = value + length;
        }
        if (zip64Offset.HasValue && !foundZip64)
            new LittleEndianWriter().UInt16(Zip64Extra).UInt16(8).UInt64((ulong)zip64Offset.Value).WriteTo(output);
        return output.ToArray();
    }

    internal static byte[] ReadAt(Stream source, long offset, int size, CancellationToken token) {
        source.Position = offset;
        var result = new byte[size];
        for (int position = 0; position < size;) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(result, position, size - position);
            if (read == 0) throw new InvalidDataException("The ZIP member metadata ended early.");
            position += read;
        }
        return result;
    }

    private static ushort U16(byte[] bytes, int offset) => (ushort)(bytes[offset] | bytes[offset + 1] << 8);
    private static uint U32(byte[] bytes, int offset) => U16(bytes, offset) | ((uint)U16(bytes, offset + 2) << 16);

    private static void Put16(byte[] bytes, int offset, ushort value) {
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
    }

    private static void Put32(byte[] bytes, int offset, uint value) {
        Put16(bytes, offset, (ushort)value);
        Put16(bytes, offset + 2, (ushort)(value >> 16));
    }
}
