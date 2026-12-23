using System.Security.Cryptography;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives.Tests;

/// <summary>Writes XAR archives that the macOS tools do not make: other encodings, split payloads and damage.</summary>
internal sealed class XarBuilder {
    private const int DigestLength = 32;
    private readonly MemoryStream _heap = new();
    private readonly StringBuilder _files = new();
    private int _id;

    internal XarBuilder() => Write(_heap, new byte[DigestLength]);

    internal byte HeaderAlgorithm { get; set; } = 3;
    internal string Prolog { get; set; } = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>";

    internal XarBuilder Raw(string xml) { _files.Append(xml); return this; }

    internal XarBuilder File(string name, byte[] content, string encoding = "application/octet-stream", byte[]? stored = null, long? offset = null) {
        stored ??= content;
        _files.Append($"<file id=\"{++_id}\"><data><archived-checksum style=\"sha256\">{Hash(stored)}</archived-checksum>"
            + $"<extracted-checksum style=\"sha256\">{Hash(content)}</extracted-checksum><encoding style=\"{encoding}\"/>"
            + $"<offset>{offset ?? _heap.Position}</offset><size>{content.Length}</size><length>{stored.Length}</length></data>"
            + $"<type>file</type><name>{name}</name></file>");
        Write(_heap, stored);
        return this;
    }

    internal XarBuilder Folder(string name, Action<XarBuilder> children) {
        _files.Append($"<file id=\"{++_id}\"><name>{name}</name><type>directory</type>");
        children(this);
        _files.Append("</file>");
        return this;
    }

    internal byte[] Build() {
        byte[] toc = Encoding.UTF8.GetBytes(Prolog
            + $"<xar><toc><checksum style=\"sha256\"><offset>0</offset><size>{DigestLength}</size></checksum>{_files}</toc></xar>");
        byte[] packed = Zlib(toc), heap = _heap.ToArray();
        using (var sha = SHA256.Create()) sha.ComputeHash(packed).CopyTo(heap, 0);
        using var output = new MemoryStream();
        Write(output, new byte[] { (byte)'x', (byte)'a', (byte)'r', (byte)'!', 0, 28, 0, 1 });
        Number(output, packed.Length, 8);
        Number(output, toc.Length, 8);
        Number(output, HeaderAlgorithm, 4);
        Write(output, packed);
        Write(output, heap);
        return output.ToArray();
    }

    internal static byte[] Zlib(byte[] content) {
        using var output = new MemoryStream();
        Write(output, new byte[] { 0x78, 0x9c });
        using (var deflate = new System.IO.Compression.DeflateStream(output, System.IO.Compression.CompressionLevel.Optimal, leaveOpen: true))
            deflate.Write(content, 0, content.Length);
        Number(output, Adler32.Hash(content), 4);
        return output.ToArray();
    }

    /// <summary>An odc cpio archive, as pkgbuild writes it.</summary>
    internal static byte[] Cpio(params (string Name, int Inode, int Links, byte[] Content)[] records) {
        using var output = new MemoryStream();
        foreach (var (name, inode, links, content) in records.Concat(new[] { ("TRAILER!!!", 0, 1, new byte[0]) })) {
            Write(output, Encoding.UTF8.GetBytes("070707" + Octal(1, 6) + Octal(inode, 6) + "100644" + Octal(0, 12) + Octal(links, 6) + Octal(0, 6)
                + Octal(1577930645, 11) + Octal(Encoding.UTF8.GetByteCount(name) + 1, 6) + Octal(content.Length, 11) + name + "\0"));
            Write(output, content);
        }
        return output.ToArray();
    }

    internal static byte[] Pbzx(byte[] content, int chunk, string magic = "pbzx") {
        using var output = new MemoryStream();
        Write(output, Encoding.ASCII.GetBytes(magic));
        Number(output, chunk, 8);
        for (int start = 0; start < content.Length; start += chunk) {
            byte[] plain = content.Skip(start).Take(chunk).ToArray(), packed = Xz(plain);
            if (packed.Length >= plain.Length) packed = plain;
            Number(output, plain.Length, 8);
            Number(output, packed.Length, 8);
            Write(output, packed);
        }
        return output.ToArray();
    }

    internal static byte[] Xz(byte[] content) {
        using var output = new MemoryStream();
        XzArchive.Compress(new MemoryStream(content), output);
        return output.ToArray();
    }

    internal static string Hash(byte[] content) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(content)).Replace("-", "").ToLowerInvariant();
    }

    private static string Octal(long value, int width) => Convert.ToString(value, 8).PadLeft(width, '0');

    private static void Write(Stream stream, byte[] bytes) => stream.Write(bytes, 0, bytes.Length);

    private static void Number(Stream stream, long value, int width) {
        for (int shift = (width - 1) * 8; shift >= 0; shift -= 8) stream.WriteByte((byte)(value >> shift));
    }
}
