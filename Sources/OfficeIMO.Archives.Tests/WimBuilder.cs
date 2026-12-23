using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

/// <summary>One file or directory of a test image.</summary>
internal sealed class WimNode {
    internal WimNode(string name, byte[]? content = null, params WimNode[] children) { Name = name; Content = content; Children = children; }
    internal string Name { get; }
    internal byte[]? Content { get; }
    internal WimNode[] Children { get; }
    internal uint Attributes { get; set; } = 0x20;
    internal ulong LinkId { get; set; }
    internal uint ReparseTag { get; set; }
    internal DateTime Modified { get; set; } = new(2024, 5, 6, 7, 8, 9, DateTimeKind.Utc);
    internal (string Name, byte[] Content)[] Streams { get; set; } = Array.Empty<(string, byte[])>();

    internal static WimNode Folder(string name, params WimNode[] children) => new(name, null, children) { Attributes = 0x10 };

    /// <summary>A symbolic link or junction whose substitute name is <paramref name="target"/>. Its print name differs.</summary>
    internal static WimNode Link(string name, string target, bool junction = false, bool directory = false) {
        byte[] text = Encoding.Unicode.GetBytes(target), shown = Encoding.Unicode.GetBytes("shown");
        using var data = new MemoryStream();
        using (var writer = new BinaryWriter(data, Encoding.Unicode, leaveOpen: true)) {
            writer.Write((ushort)0); writer.Write((ushort)text.Length); writer.Write((ushort)text.Length); writer.Write((ushort)shown.Length);
            if (!junction) writer.Write(1);
            writer.Write(text); writer.Write(shown);
        }
        return new WimNode(name, data.ToArray()) {
            Attributes = junction || directory ? 0x410u : 0x400u, ReparseTag = junction ? 0xA0000003 : 0xA000000C
        };
    }
}

/// <summary>Writes WIM files from Microsoft's "Windows Imaging File Format (WIM)" paper.</summary>
internal sealed class WimBuilder {
    private readonly List<(byte[] Data, bool Metadata, int Part)> _resources = new();
    private readonly Dictionary<string, int> _known = new();

    internal ArchiveCompression Compression { get; set; }
    internal int ChunkSize { get; set; } = 32768;
    internal int Parts { get; set; } = 1;
    /// <summary>Compresses one chunk. A result that is not smaller stores the chunk.</summary>
    internal Func<byte[], byte[]>? Encoder { get; set; }
    internal List<WimNode[]> Images { get; } = new();

    internal byte[] Build() => BuildParts().Single();

    internal IReadOnlyList<byte[]> BuildParts() {
        Encoder ??= Compression == ArchiveCompression.Xpress ? WimEncoders.Xpress : data => WimEncoders.Lzx(data, 32768, 1);
        List<byte[]> metadata = Images.Select(Metadata).ToList();
        var parts = new List<byte[]>();
        for (int part = 1; part <= Parts; part++) {
            using var output = new MemoryStream();
            output.Write(new byte[208], 0, 208);
            using var table = new MemoryStream();
            foreach (var (data, _, _) in _resources.Where(resource => resource.Part == part)) Resource(output, table, data, 0, part);
            // The first part holds every image's metadata.
            if (part == 1) foreach (byte[] image in metadata) Resource(output, table, image, 2, part);
            long lookup = output.Length;
            table.WriteTo(output);
            long xml = output.Length;
            byte[] text = Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes("<WIM>"
                + string.Concat(Enumerable.Range(1, Images.Count).Select(index => $"<IMAGE INDEX=\"{index}\"></IMAGE>")) + "</WIM>")).ToArray();
            output.Write(text, 0, text.Length);

            output.Position = 0;
            using var writer = new BinaryWriter(output, Encoding.ASCII, leaveOpen: true);
            writer.Write(Encoding.ASCII.GetBytes("MSWIM\0\0\0"));
            writer.Write(208); writer.Write(0x10D00);
            writer.Write(Compression switch { ArchiveCompression.Xpress => 0x20002, ArchiveCompression.Lzx => 0x40002, _ => 0 } | (Parts > 1 ? 8 : 0));
            writer.Write(Compression == ArchiveCompression.Stored ? 0 : ChunkSize);
            writer.Write(Enumerable.Range(1, 16).Select(value => (byte)value).ToArray());
            writer.Write((ushort)part); writer.Write((ushort)Parts); writer.Write(Images.Count);
            Header(writer, lookup, xml - lookup, xml - lookup, 0);
            Header(writer, xml, text.Length, text.Length, 0);
            parts.Add(output.ToArray());
        }
        return parts;
    }

    private void Resource(MemoryStream output, MemoryStream table, byte[] data, byte flags, int part) {
        long start = output.Length;
        output.Position = start;
        if (Compression == ArchiveCompression.Stored) output.Write(data, 0, data.Length);
        else {
            flags |= 4;
            var chunks = new List<byte[]>();
            for (int offset = 0; offset < data.Length; offset += ChunkSize) {
                byte[] chunk = data.Skip(offset).Take(ChunkSize).ToArray(), packed = Encoder!(chunk);
                chunks.Add(packed.Length < chunk.Length ? packed : chunk);
            }
            int next = 0;
            foreach (byte[] chunk in chunks.Take(chunks.Count - 1)) output.Write(BitConverter.GetBytes(next += chunk.Length), 0, 4);
            foreach (byte[] chunk in chunks) output.Write(chunk, 0, chunk.Length);
        }
        using var writer = new BinaryWriter(table, Encoding.ASCII, leaveOpen: true);
        Header(writer, start, output.Length - start, data.Length, flags);
        writer.Write((ushort)part); writer.Write(1); writer.Write(Hash(data));
    }

    private static void Header(BinaryWriter writer, long offset, long packed, long size, byte flags) {
        writer.Write(packed | (long)flags << 56); writer.Write(offset); writer.Write(size);
    }

    private byte[] Metadata(WimNode[] children) {
        using var output = new MemoryStream();
        using var writer = new BinaryWriter(output);
        writer.Write(8L);
        long root = Entry(writer, WimNode.Folder(string.Empty, children));
        writer.Write(0L);
        Directory(writer, children, root);
        return output.ToArray();
    }

    private void Directory(BinaryWriter writer, WimNode[] children, long parent) {
        writer.Seek(0, SeekOrigin.End);
        long start = writer.BaseStream.Position;
        long[] entries = children.Select(child => Entry(writer, child)).ToArray();
        writer.Write(0L);
        writer.BaseStream.Position = parent + 16;
        writer.Write(start);
        for (int index = 0; index < children.Length; index++)
            if ((children[index].Attributes & 0x410) == 0x10 || children[index].Children.Length != 0) Directory(writer, children[index].Children, entries[index]);
        writer.Seek(0, SeekOrigin.End);
    }

    private long Entry(BinaryWriter writer, WimNode node) {
        long start = writer.BaseStream.Position;
        byte[] name = Encoding.Unicode.GetBytes(node.Name), hash = Add(node.Content);
        // With named streams, the content moves to an unnamed stream entry.
        bool streams = node.Streams.Length != 0;
        writer.Write((long)Aligned(102 + name.Length + 2)); writer.Write(node.Attributes); writer.Write(-1);
        writer.Write(new byte[24]);
        long time = node.Modified.ToFileTimeUtc();
        writer.Write(time - 20_000_000); writer.Write(time + 20_000_000); writer.Write(time);
        writer.Write(streams ? new byte[20] : hash);
        writer.Write(0);
        writer.Write(node.ReparseTag != 0 ? node.ReparseTag : node.LinkId);
        writer.Write((ushort)(streams ? node.Streams.Length + 1 : 0)); writer.Write((ushort)0); writer.Write((ushort)name.Length);
        writer.Write(name);
        Pad(writer, 2);
        if (streams) {
            Stream(writer, string.Empty, hash);
            foreach (var (streamName, content) in node.Streams) Stream(writer, streamName, Add(content));
        }
        return start;
    }

    private static void Stream(BinaryWriter writer, string name, byte[] hash) {
        byte[] text = Encoding.Unicode.GetBytes(name);
        writer.Write((long)Aligned(38 + text.Length + 2)); writer.Write(0L); writer.Write(hash);
        writer.Write((ushort)text.Length); writer.Write(text);
        Pad(writer, 2);
    }

    private static int Aligned(int length) => (length + 7) & ~7;

    private static void Pad(BinaryWriter writer, int terminator) {
        int position = (int)writer.BaseStream.Position;
        writer.Write(new byte[Aligned(position + terminator) - position]);
    }

    private byte[] Add(byte[]? content) {
        if (content is not { Length: > 0 }) return new byte[20];
        byte[] hash = Hash(content);
        if (!_known.ContainsKey(Convert.ToBase64String(hash))) {
            _known.Add(Convert.ToBase64String(hash), _resources.Count);
            _resources.Add((content, false, _resources.Count % Parts + 1));
        }
        return hash;
    }

    private static byte[] Hash(byte[] data) { using var sha = SHA1.Create(); return sha.ComputeHash(data); }
}
