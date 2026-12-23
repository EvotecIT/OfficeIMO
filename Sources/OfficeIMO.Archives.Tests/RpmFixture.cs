using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

/// <summary>Writes RPM files from the published package layout, because this library only reads them. The opt-in tool interop
/// test checks the result with bsdtar.</summary>
internal sealed class RpmFixture {
    internal sealed class Item {
        internal string Path = string.Empty;
        internal int Mode = 0x81a4;
        internal byte[] Content = Array.Empty<byte>();
        internal string Link = string.Empty;
        internal int Flags;
        internal int Inode;
        // The content the header's size and digest describe, when it differs from what the payload stores.
        internal byte[]? Declared;
        // The payload record is left out, or holds no content because another name of the same file carries it.
        internal bool Omit, NoContent;
    }

    internal const string Text = "An RPM payload file.\n";
    internal const string Script = "echo installing\nexit 0\n";
    internal const string Description = "First paragraph.\n\nSecond paragraph.";
    internal static readonly DateTimeOffset Time = DateTimeOffset.FromUnixTimeSeconds(1700000000);
    internal static readonly byte[] Signature = { 0x89, 0x01, 0x33, 0x04 };

    internal List<Item> Items = new() {
        new() { Path = "/etc/sample.conf", Content = Encoding.UTF8.GetBytes("key=value\n"), Flags = 17, Inode = 1 },
        new() { Path = "/usr/share/sample", Mode = 0x41ed, Inode = 2 },
        new() { Path = "/usr/share/sample/alias.txt", Content = Encoding.UTF8.GetBytes(Text), NoContent = true, Inode = 3 },
        new() { Path = "/usr/share/sample/current", Mode = 0xa1ff, Link = "readme.txt", Inode = 4 },
        new() { Path = "/usr/share/sample/empty", Inode = 5 },
        new() { Path = "/usr/share/sample/readme.txt", Content = Encoding.UTF8.GetBytes(Text), Inode = 3 },
        new() { Path = "/var/log/sample.log", Flags = 64, Omit = true, Inode = 6 }
    };
    internal string? Compressor = "gzip";
    internal Func<byte[], byte[]> Compress = data => Pack(data, ArchiveCompression.GZip);
    internal bool Stripped, Source, WithoutDigests;
    internal Action<byte[]>? DamagePayload;

    internal static byte[] Pack(byte[] data, ArchiveCompression method) {
        if (method == ArchiveCompression.Stored) return data;
        using var output = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(data, writable: false), output, method);
        return output.ToArray();
    }

    internal static string Hex(byte[] value) => BitConverter.ToString(value).Replace("-", string.Empty).ToLowerInvariant();
    private static byte[] Hash(HashAlgorithm algorithm, params byte[][] parts) {
        using (algorithm) return algorithm.ComputeHash(parts.SelectMany(part => part).ToArray());
    }

    internal byte[] Build() {
        byte[] cpio = Payload(), payload = Compress(cpio);
        string payloadDigest = Hex(Hash(SHA256.Create(), payload));
        DamagePayload?.Invoke(payload);
        string[] directories = Items.Select(item => Directory(item.Path)).Distinct().ToArray();
        var main = new HeaderBuilder(63) {
            { 1000, "sample" }, { 1001, "1.2.3" }, { 1002, "4.fc40" }, { 1003, new[] { 2 } },
            { 1014, "MIT" }, { 1011, "Sample Vendor" }, { 1015, "Packager <packager@example.org>" }, { 1020, "https://example.org/" },
            { 1006, new[] { 1700000000 } }, { 1009, new[] { Items.Sum(item => item.Content.Length) } }, { 1022, "x86_64" }, { 1021, "linux" },
            { 1023, Script }, { 1085, "/bin/sh" }, { 1086, "/sbin/ldconfig" },
            { 1117, Items.Select(item => item.Path.Substring(Directory(item.Path).Length)).ToArray() }, { 1118, directories },
            { 1116, Items.Select(item => Array.IndexOf(directories, Directory(item.Path))).ToArray() },
            { 1028, Items.Select(item => (item.Mode & 0xf000) switch {
                0x4000 => 4096, 0xa000 => item.Link.Length, _ => (item.Declared ?? item.Content).Length }).ToArray() },
            { 1030, Items.Select(item => (short)item.Mode).ToArray() }, { 1034, Items.Select(_ => 1700000000).ToArray() },
            { 1035, Items.Select(item => (item.Mode & 0xf000) == 0x8000 && !item.Omit
                ? Hex(Hash(SHA256.Create(), item.Declared ?? item.Content)) : string.Empty).ToArray() },
            { 1036, Items.Select(item => item.Link).ToArray() }, { 1037, Items.Select(item => item.Flags).ToArray() },
            { 1039, Items.Select(_ => "root").ToArray() }, { 1040, Items.Select(_ => "wheel").ToArray() },
            { 1095, Items.Select(_ => 1).ToArray() }, { 1096, Items.Select(item => item.Inode).ToArray() }, { 5011, new[] { 8 } },
            { 1049, new[] { "/bin/sh", "libsample" } }, { 1048, new[] { 0, 12 } }, { 1050, new[] { string.Empty, "1.0" } },
            { 1047, new[] { "sample" } }, { 1112, new[] { 8 } }, { 1113, new[] { "2:1.2.3-4.fc40" } },
            { 1124, "cpio" }, { 5093, new[] { 8 } }
        };
        main.AddTranslated(1004, "A sample package");
        main.AddTranslated(1005, Description);
        if (Compressor != null) main.Add(1125, Compressor);
        if (Source) main.Add(1106, new[] { 1 }); else main.Add(1044, "sample-1.2.3-4.fc40.src.rpm");
        if (!WithoutDigests) {
            main.Add(5092, new[] { payloadDigest });
            main.Add(5097, new[] { Hex(Hash(SHA256.Create(), cpio)) });
        }
        byte[] header = main.Build();
        var signature = new HeaderBuilder(62) { { 268, Signature }, { 1000, new[] { header.Length + payload.Length } } };
        if (!WithoutDigests) {
            signature.Add(269, Hex(Hash(SHA1.Create(), header)));
            signature.Add(273, Hex(Hash(SHA256.Create(), header)));
            signature.Add(1004, Hash(MD5.Create(), header, payload));
        }
        byte[] signed = signature.Build();
        var lead = new byte[96];
        new byte[] { 0xed, 0xab, 0xee, 0xdb, 3, 0, 0, (byte)(Source ? 1 : 0), 0, 1 }.CopyTo(lead, 0);
        Encoding.ASCII.GetBytes("sample-1.2.3-4.fc40").CopyTo(lead, 10);
        lead[77] = 1; lead[79] = 5;
        return lead.Concat(signed).Concat(new byte[(8 - signed.Length % 8) % 8]).Concat(header).Concat(payload).ToArray();
    }

    private static string Directory(string path) => path.Substring(0, path.LastIndexOf('/') + 1);

    private byte[] Payload() {
        using var output = new MemoryStream();
        for (int index = 0; index < Items.Count; index++) {
            Item item = Items[index];
            if (item.Omit) continue;
            bool directory = (item.Mode & 0xf000) == 0x4000;
            byte[] content = item.Link.Length != 0 ? Encoding.UTF8.GetBytes(item.Link) : item.NoContent || directory ? Array.Empty<byte>() : item.Content;
            if (Stripped) {
                Write(output, "07070X" + index.ToString("x8"), content);
            } else {
                int links = Items.Count(other => other.Inode == item.Inode);
                Record(output, item.Path[0] == '/' ? "." + item.Path : item.Path, item.Inode, item.Mode, links, content);
            }
        }
        Record(output, "TRAILER!!!", 0, 0, 1, Array.Empty<byte>());
        return output.ToArray();
    }

    private static void Record(Stream output, string name, int inode, int mode, int links, byte[] content) {
        int[] fields = { inode, mode, 0, 0, links, name == "TRAILER!!!" ? 0 : 1700000000, content.Length, 0, 1, 0, 0, name.Length + 1, 0 };
        Write(output, "070701" + string.Concat(fields.Select(field => field.ToString("x8"))) + name + "\0", content);
    }

    private static void Write(Stream output, string header, byte[] content) {
        foreach (byte[] part in new[] { Encoding.ASCII.GetBytes(header), content }) {
            output.Write(part, 0, part.Length);
            while (output.Length % 4 != 0) output.WriteByte(0);
        }
    }

    /// <summary>One header structure whose first entry is the immutable region covering the others.</summary>
    private sealed class HeaderBuilder(int region) : System.Collections.IEnumerable {
        private readonly SortedDictionary<int, (int Type, int Count, int Align, byte[] Data)> _entries = new();

        internal void Add(int tag, string value) => _entries.Add(tag, (6, 1, 1, Text(value)));
        internal void Add(int tag, string[] values) => _entries.Add(tag, (8, values.Length, 1, values.SelectMany(Text).ToArray()));
        internal void Add(int tag, int[] values) => _entries.Add(tag, (4, values.Length, 4, values.SelectMany(Number).ToArray()));
        internal void Add(int tag, short[] values) => _entries.Add(tag, (3, values.Length, 2, values.SelectMany(value => Number(value).Skip(2)).ToArray()));
        internal void Add(int tag, byte[] value) => _entries.Add(tag, (7, value.Length, 1, value));
        internal void AddTranslated(int tag, string value) => _entries.Add(tag, (9, 1, 1, Text(value)));

        internal byte[] Build() {
            using var store = new MemoryStream();
            var index = new List<byte[]>();
            foreach (var pair in _entries) {
                while (store.Length % pair.Value.Align != 0) store.WriteByte(0);
                index.Add(Entry(pair.Key, pair.Value.Type, (int)store.Length, pair.Value.Count));
                store.Write(pair.Value.Data, 0, pair.Value.Data.Length);
            }
            int count = _entries.Count + 1, trailer = (int)store.Length;
            index.Insert(0, Entry(region, 7, trailer, 16));
            byte[] end = Entry(region, 7, -16 * count, 16);
            store.Write(end, 0, end.Length);
            return new byte[] { 0x8e, 0xad, 0xe8, 1, 0, 0, 0, 0 }.Concat(Number(count)).Concat(Number((int)store.Length))
                .Concat(index.SelectMany(entry => entry)).Concat(store.ToArray()).ToArray();
        }

        private static byte[] Entry(params int[] values) => values.SelectMany(Number).ToArray();
        private static byte[] Text(string value) => Encoding.UTF8.GetBytes(value + "\0");
        internal static byte[] Number(int value) => new[] { (byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value };
        public System.Collections.IEnumerator GetEnumerator() => _entries.GetEnumerator();
    }
}
