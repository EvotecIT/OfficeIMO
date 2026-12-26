using System.Text;

namespace OfficeIMO.Email.Tests;

/// <summary>
/// Writes small NSF databases for tests. The structures follow databases made by Notes and Domino, which
/// <see cref="NsfCorpusTests"/> reads when they are available, and the public format description for the rest.
/// </summary>
internal sealed class NsfTestDatabase {
    private const int PageLength = 256;
    private const int RrvLength = 512;
    private const int BucketLength = 8192;
    private const int SectorLength = 512;
    private const uint FirstIdentifier = 0x102;

    internal const int Summary = 0x0004;
    internal const int Encrypted = 0x0010;
    internal const int Placeholder = 0x0100;
    internal const int TypeImplied = 0x0008;

    private readonly List<(string Name, int Type)> _fields = new();
    private readonly List<byte[]> _records = new();
    private readonly List<bool> _inBucket = new();
    private readonly Dictionary<int, byte[]> _separateContents = new();

    internal uint Version { get; set; } = 43;
    internal uint EncryptionTrailer { get; set; }

    /// <summary>Number of records in the first index bucket. The second bucket begins with the next one.</summary>
    internal int? FirstIndexLength { get; set; }

    /// <summary>True to keep a copy of the first index bucket in the superblock, as databases in use have.</summary>
    internal bool HasIndexInSuperblock { get; set; } = true;

    /// <summary>Position of every record in the last database that was written.</summary>
    internal List<int> Offsets { get; } = new();

    internal uint NextIdentifier => FirstIdentifier + 4 * (uint)_records.Count;

    /// <param name="items">Fields of the note.</param>
    /// <param name="inBucket">True to store the note in a shared bucket.</param>
    /// <param name="status">Status flags of the note.</param>
    /// <param name="noteClass">1 for a document, 8 for a view or folder.</param>
    /// <param name="hasSeparateContent">True to store the values without the summary flag in an object at the end of the file.</param>
    /// <param name="unusedLength">Number of unused bytes at the end of that object.</param>
    /// <param name="universalId">The 16 bytes that identify the note in every copy of the database.</param>
    internal uint AddNote(IEnumerable<Item> items, bool inBucket = false, int status = 0, int noteClass = 1, bool hasSeparateContent = false,
        int unusedLength = 0, byte[]? universalId = null) {
        Item[] ordered = items.ToArray();
        uint identifier = NextIdentifier;
        byte[] summary = Join(ordered.Where(item => (item.Flags & Summary) != 0).Select(item => item.Value));
        byte[] content = Join(ordered.Where(item => (item.Flags & Summary) == 0).Select(item => item.Value));
        int contentOffset = 100 + 8 * ordered.Length + summary.Length;
        var note = new byte[contentOffset + (hasSeparateContent ? 0 : content.Length)];
        note[0] = 4;
        UInt32(note, 2, (uint)note.Length);
        UInt32(note, 6, identifier);
        universalId?.CopyTo(note, 10);
        UInt16(note, 38, status);
        UInt16(note, 40, noteClass);
        UInt16(note, 50, ordered.Length);
        UInt32(note, 56, (uint)contentOffset);
        UInt32(note, 60, (uint)content.Length);
        if (hasSeparateContent) {
            var record = new byte[68 + content.Length + unusedLength];
            record[0] = 0x10;
            UInt32(record, 2, (uint)record.Length);
            UInt32(record, 6, identifier);
            content.CopyTo(record, 68);
            UInt32(note, 60, (uint)record.Length);
            _separateContents.Add(_records.Count, record);
        }
        for (int index = 0; index < ordered.Length; index++) {
            Item item = ordered[index];
            int field = _fields.IndexOf((item.Name, item.Type));
            if (field < 0) {
                field = _fields.Count;
                _fields.Add((item.Name, item.Type));
            }
            UInt16(note, 100 + 8 * index, field);
            UInt16(note, 102 + 8 * index, item.Flags | TypeImplied);
            UInt16(note, 104 + 8 * index, item.Value.Length);
        }
        summary.CopyTo(note, 100 + 8 * ordered.Length);
        if (!hasSeparateContent) content.CopyTo(note, contentOffset);
        _records.Add(note);
        _inBucket.Add(inBucket);
        return identifier;
    }

    /// <summary>Stores the bytes of a file and returns the value of its <c>$FILE</c> item.</summary>
    /// <param name="name">File name.</param>
    /// <param name="stored">Bytes in the database.</param>
    /// <param name="length">Size of the file before compression.</param>
    /// <param name="compression">Zero for none, 1 for Huffman and 2 for LZ1.</param>
    /// <param name="hash">SHA-1 of the stored bytes for the header of ODS 52, or null for the older header.</param>
    /// <param name="isMessageText">True for a MIME part of the message instead of an attachment.</param>
    internal Item AddFile(string name, byte[] stored, int length, int compression = 0, string? hash = null, bool isMessageText = false) {
        uint identifier = AddObject(stored, noteClass: 1, kind: 0x81, hash);

        byte[] fileName = Encoding.ASCII.GetBytes(name);
        var value = new byte[36 + fileName.Length];
        UInt32(value, 2, identifier);
        UInt16(value, 6, fileName.Length);
        UInt16(value, 8, isMessageText ? 0x0900 : 0);
        UInt16(value, 10, compression);
        UInt16(value, 14, isMessageText ? 2 : 0);
        UInt32(value, 16, (uint)length);
        fileName.CopyTo(value, 36);
        return new Item("$FILE", 0x0003, Summary, value);
    }

    /// <summary>Adds a folder with the given notes. The title has the name and its aliases, separated by a bar.</summary>
    /// <param name="title">Name with its aliases.</param>
    /// <param name="identifiers">Notes in the folder, in ascending order.</param>
    /// <param name="change">Alters the stored list to damage it.</param>
    internal uint AddFolder(string title, IReadOnlyList<uint> identifiers, Action<byte[]>? change = null) {
        // Runs of identifiers that follow each other: the length less one and the first identifier.
        var runs = new List<byte[]>();
        for (int index = 0; index < identifiers.Count;) {
            int length = 1;
            while (length < 256 && index + length < identifiers.Count && identifiers[index + length] == identifiers[index] + 4 * length) length++;
            var run = new byte[5];
            run[0] = (byte)(length - 1);
            UInt32(run, 1, identifiers[index]);
            runs.Add(run);
            index += length;
        }
        var header = new byte[18];
        header[0] = 4;
        UInt16(header, 4, identifiers.Count);
        UInt16(header, 6, runs.Count);
        header[8] = 1;
        byte[] table = Join(new[] { header }.Concat(runs));
        change?.Invoke(table);
        var reference = new byte[6];
        reference[0] = 10;
        UInt32(reference, 2, AddObject(table, noteClass: 8, kind: 1, hash: null));
        return AddNote(new[] { Text("$TITLE", title), Text("$Flags", "FY"), new Item("$FolderIDTable", 0x0003, Summary, reference) }, noteClass: 8);
    }

    /// <summary>Adds a view, or a folder that was never used.</summary>
    internal uint AddView(string title, string flags = "Y") => AddNote(new[] { Text("$TITLE", title), Text("$Flags", flags) }, noteClass: 8);

    private uint AddObject(byte[] stored, int noteClass, byte kind, string? hash) {
        uint identifier = NextIdentifier;
        int headerLength = hash == null ? 22 : 115;
        var record = new byte[headerLength + stored.Length];
        record[0] = (byte)(hash == null ? 0x07 : 0x1B);
        UInt32(record, 2, (uint)record.Length);
        // The class of the note and the kind of object. Unlike a note, an object does not repeat its identifier.
        UInt16(record, 6, noteClass);
        record[10] = kind;
        if (hash != null) Encoding.ASCII.GetBytes(hash).CopyTo(record, 24);
        stored.CopyTo(record, headerLength);
        _records.Add(record);
        _inBucket.Add(false);
        return identifier;
    }

    internal byte[] ToArray() {
        Offsets.Clear();
        byte[] descriptors = CreateDescriptors();
        // Pages 0-3 hold the file header. Everything else starts at the page given here.
        int superblockLength = 100 + 14 + 8192 + RrvLength + 12;
        int descriptorPage = 4 + Pages(superblockLength);
        int rrvPage = descriptorPage + Pages(descriptors.Length);
        int bucketPage = rrvPage + 2 * Pages(RrvLength);
        int nextPage = bucketPage + Pages(BucketLength);

        byte[] firstRrv = CreateIndex(FirstIdentifier);
        byte[] secondRrv = CreateIndex(FirstIdentifier + 4 * (uint)(FirstIndexLength ?? 0));
        int firstLength = FirstIndexLength ?? int.MaxValue;
        var bucket = new byte[BucketLength];
        int bucketEnd = 66;
        int slots = 0;
        const int slotTable = BucketLength - 16;
        var pages = new List<(int Offset, byte[] Bytes)>();
        for (int index = 0; index < _records.Count; index++) {
            byte[] record = _records[index];
            byte[] rrv = index < firstLength ? firstRrv : secondRrv;
            int entry = 32 + 8 * (index < firstLength ? index : index - firstLength);
            if (_inBucket[index]) {
                slots++;
                record.CopyTo(bucket, bucketEnd);
                UInt16(bucket, slotTable - 4 * slots, bucketEnd);
                UInt16(bucket, slotTable - 4 * slots + 2, record.Length);
                UInt32(rrv, entry, 0x80000001);
                UInt32(rrv, entry + 4, (uint)slots);
                Offsets.Add(bucketPage * PageLength + bucketEnd);
                bucketEnd += record.Length;
            } else {
                UInt32(rrv, entry, (uint)nextPage);
                pages.Add((nextPage * PageLength, record));
                Offsets.Add(nextPage * PageLength);
                nextPage += Pages(record.Length);
            }
        }
        foreach (KeyValuePair<int, byte[]> content in _separateContents) {
            UInt32(_records[content.Key], 56, (uint)nextPage);
            pages.Add((nextPage * PageLength, content.Value));
            nextPage += Pages(content.Value.Length);
        }
        bucket[0] = 2;
        bucket[1] = 0x42;
        UInt32(bucket, 6, BucketLength);
        UInt32(bucket, 44, (uint)slots);
        UInt32(bucket, 50, BucketLength - slotTable);
        // Every sector gives up one nibble for a marker. The originals are kept at the end of the bucket.
        for (int sector = 0; sector < BucketLength / SectorLength; sector++) {
            int marker = sector * SectorLength + 66;
            bucket[BucketLength - 1 - sector / 2] |= (byte)((bucket[marker] & 0xF) << (sector % 2 == 0 ? 4 : 0));
            bucket[marker] = (byte)(bucket[marker] & 0xF0 | 0x5);
        }

        var file = new byte[nextPage * PageLength];
        file[0] = 0x1A;
        UInt32(file, 2, 1024);
        UInt32(file, 6, Version);
        UInt16(file, 76, RrvLength);
        UInt32(file, 560, 4);
        UInt32(file, 628, (uint)descriptorPage);
        UInt32(file, 640, EncryptionTrailer);

        int superblock = 4 * PageLength;
        file[superblock] = 0x0E;
        UInt32(file, superblock + 10, 14 + 8192 + RrvLength);
        UInt32(file, superblock + 14, 1);
        UInt32(file, superblock + 60, 1);
        UInt32(file, superblock + 64, (uint)superblockLength);
        UInt32(file, superblock + 70, 1);
        UInt32(file, superblock + 100 + 14 + 210, (uint)bucketPage);
        if (HasIndexInSuperblock) {
            UInt32(file, superblock + 26, RrvLength);
            firstRrv.CopyTo(file, superblock + 100 + 14 + 8192);
        }

        descriptors.CopyTo(file, descriptorPage * PageLength);
        UInt32(file, descriptorPage * PageLength + 66 + 4, (uint)rrvPage);
        firstRrv.CopyTo(file, rrvPage * PageLength);
        if (FirstIndexLength != null) {
            UInt32(file, descriptorPage * PageLength + 74 + 4, (uint)(rrvPage + Pages(RrvLength)));
            secondRrv.CopyTo(file, (rrvPage + Pages(RrvLength)) * PageLength);
        }
        bucket.CopyTo(file, bucketPage * PageLength);
        foreach ((int offset, byte[] bytes) in pages) bytes.CopyTo(file, offset);
        return file;
    }

    private static byte[] CreateIndex(uint firstIdentifier) {
        var index = new byte[RrvLength];
        index[0] = 6;
        index[1] = 0x20;
        UInt32(index, 6, firstIdentifier);
        return index;
    }

    private byte[] CreateDescriptors() {
        int indexLength = FirstIndexLength == null ? 8 : 16;
        byte[][] names = _fields.Select(field => Encoding.ASCII.GetBytes(field.Name)).ToArray();
        int bodyLength = indexLength + 10 * _fields.Count + 4 + names.Sum(name => name.Length);
        // The body is one segment that is stored without compression.
        var block = new byte[66 + 4 + bodyLength + 12];
        block[0] = 1;
        UInt32(block, 6, (uint)bodyLength);
        UInt32(block, 10, 1);
        UInt32(block, 14, (uint)block.Length);
        UInt32(block, 26, (uint)_fields.Count);
        UInt32(block, 30, 1);
        UInt32(block, 38, (uint)indexLength / 8);
        UInt32(block, 66, 0x80000000 | (uint)bodyLength);
        int body = 70;
        UInt32(block, body + 4, FirstIdentifier);
        if (FirstIndexLength is { } firstLength) UInt32(block, body + 12, FirstIdentifier + 4 * (uint)firstLength);
        int nameOffset = 0;
        for (int index = 0; index < _fields.Count; index++) {
            int entry = body + indexLength + 10 * index;
            UInt32(block, entry, (uint)nameOffset);
            UInt16(block, entry + 4, names[index].Length);
            UInt16(block, entry + 6, _fields[index].Type);
            names[index].CopyTo(block, body + indexLength + 10 * _fields.Count + 4 + nameOffset);
            nameOffset += names[index].Length;
        }
        return block;
    }

    internal static Item Text(string name, string value) => new(name, 0x0500, Summary, Encoding.ASCII.GetBytes(value));

    internal static Item TextList(string name, params string[] values) {
        var sizes = new byte[2 + 2 * values.Length];
        UInt16(sizes, 0, values.Length);
        for (int index = 0; index < values.Length; index++) UInt16(sizes, 2 + 2 * index, values[index].Length);
        return new Item(name, 0x0501, Summary, Join(new[] { sizes, Encoding.ASCII.GetBytes(string.Concat(values)) }));
    }

    internal static Item Time(string name, DateTime value, byte zone = 0) => new(name, 0x0400, Summary, Time(value, zone));

    /// <summary>Creates a list of times, or one time when there is only one, as Notes does.</summary>
    internal static Item Times(string name, params DateTime[] values) {
        if (values.Length == 1) return Time(name, values[0]);
        var header = new byte[4];
        UInt16(header, 0, values.Length);
        return new Item(name, 0x0401, Summary, Join(values.Select(value => Time(value, zone: 0)).Prepend(header)));
    }

    /// <summary>Creates a date without a time.</summary>
    internal static Item Date(string name, DateTime value) {
        byte[] bytes = Time(value.Date, zone: 0);
        UInt32(bytes, 0, uint.MaxValue);
        return new Item(name, 0x0400, Summary, bytes);
    }

    private static byte[] Time(DateTime value, byte zone) {
        var bytes = new byte[8];
        UInt32(bytes, 0, (uint)(value.TimeOfDay.TotalMilliseconds / 10));
        UInt32(bytes, 4, (uint)(2440588 + (value.Date - new DateTime(1970, 1, 1)).Days) | (uint)zone << 24);
        return bytes;
    }

    internal static Item Number(string name, double value) => new(name, 0x0300, Summary, BitConverter.GetBytes(value));

    /// <summary>Creates a field that keeps the header line it came from, as Notes stores internet mail.</summary>
    internal static Item Header(string field, string name, string value) {
        byte[] text = Encoding.ASCII.GetBytes(value + name + ": " + value + "\r\n");
        var header = new byte[14];
        UInt16(header, 0, header.Length);
        UInt32(header, 2, 0x0A);
        UInt16(header, 6, value.Length);
        UInt16(header, 8, name.Length);
        UInt16(header, 10, 2);
        UInt16(header, 12, value.Length + 2);
        return new Item(field, 0x0502, Summary, Join(new[] { header, text }));
    }

    /// <summary>Creates one stored MIME part. Type 1 starts or ends a multipart, type 2 has content.</summary>
    internal static Item MimePart(int type, string boundary, string headers, string content, bool isStoredAsFile = false) {
        byte[] text = Encoding.ASCII.GetBytes(boundary + headers + content);
        var header = new byte[20];
        UInt16(header, 0, 2);
        UInt32(header, 2, isStoredAsFile ? 0x0Fu : 0x03u);
        header[6] = (byte)type;
        UInt16(header, 8, text.Length);
        UInt16(header, 10, boundary.Length);
        UInt16(header, 12, headers.Length);
        return new Item("Body", 0x0019, 0, Join(new[] { header, text }));
    }

    internal static Item RichText(params byte[][] records) => RichText("Body", records);

    internal static Item RichText(string name, params byte[][] records) => new(name, 0x0001, 0, Join(records));

    /// <summary>Creates a run of LMBCS text. Font flag 1 is bold.</summary>
    internal static byte[] TextRun(byte[] text, int fontFlags = 0) {
        var record = new byte[8 + text.Length + text.Length % 2];
        record[0] = 0x85;
        record[1] = 0xFF;
        UInt16(record, 2, 8 + text.Length);
        record[5] = (byte)fontFlags;
        text.CopyTo(record, 8);
        return record;
    }

    /// <summary>Creates the records of a picture. Without a declared length only the graphic record of an older format is written.</summary>
    internal static byte[] Picture(byte[] content, int? declaredLength) {
        var graphic = new byte[28];
        graphic[0] = 0x99;
        UInt32(graphic, 2, 28);
        if (declaredLength == null) return graphic;
        var header = new byte[28];
        header[0] = 0x7D;
        UInt32(header, 2, 28);
        UInt16(header, 6, 1);
        UInt32(header, 12, (uint)declaredLength.Value);
        UInt32(header, 16, 1);
        var segment = new byte[10 + content.Length + content.Length % 2];
        segment[0] = 0x7C;
        UInt32(segment, 2, (uint)(10 + content.Length));
        UInt16(segment, 6, content.Length);
        UInt16(segment, 8, content.Length);
        content.CopyTo(segment, 10);
        return Join(new[] { graphic, header, segment });
    }

    /// <summary>Creates the records that show the place of an attachment as an icon.</summary>
    /// <param name="hasEnd">False to leave out the record that ends the icon.</param>
    internal static byte[] FileIcon(bool hasEnd = true) =>
        Join(new[] {
            new byte[] { 0xA9, 0xFF, 12, 0, 4, 0, 8, 0, 0, 0, 0, 0 }, Picture(Array.Empty<byte>(), null),
            hasEnd ? new byte[] { 0xAA, 0x02 } : Array.Empty<byte>()
        });

    internal static readonly byte[] Paragraph = { 0x81, 0x02 };

    internal static byte[] Join(IEnumerable<byte[]> parts) => parts.SelectMany(part => part).ToArray();

    internal static void UInt16(byte[] bytes, int offset, int value) =>
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(offset), checked((ushort)value));

    internal static void UInt32(byte[] bytes, int offset, uint value) =>
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(offset), value);

    private static int Pages(int length) => (length + PageLength - 1) / PageLength;

    internal sealed record Item(string Name, int Type, int Flags, byte[] Value);
}
