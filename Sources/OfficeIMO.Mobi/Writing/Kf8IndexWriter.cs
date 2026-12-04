using static OfficeIMO.Mobi.Kf8Binary;

namespace OfficeIMO.Mobi;

internal sealed class Kf8IndexWriter(params (byte Tag, byte Width)[] tags) {
    private const int HeaderSize = 192;
    private const int RecordLimit = 65532;
    private readonly List<(string Name, byte[] Bytes)> _rows = new();
    private readonly List<byte[]> _labels = new();
    private readonly MemoryStream _labelRecord = new();

    internal int AddLabel(string value) {
        byte[] bytes = Utf8.GetBytes(value);
        if (bytes.Length > 4096) throw new InvalidDataException("An AZW3 navigation label exceeds 4096 UTF-8 bytes.");
        if (_labelRecord.Length + bytes.Length + 5 > RecordLimit) FlushLabels();
        int address = (_labels.Count << 16) | (int)_labelRecord.Position;
        Variable(_labelRecord, bytes.Length);
        Append(_labelRecord, bytes);
        return address;
    }

    internal void Add(string name, params int?[] fields) {
        if (fields.Length != tags.Sum(tag => tag.Width)) throw new ArgumentException("INDX fields do not match TAGX.", nameof(fields));
        byte[] nameBytes = Utf8.GetBytes(name);
        using var row = new MemoryStream();
        row.WriteByte(checked((byte)nameBytes.Length));
        Append(row, nameBytes);
        int controls = 0, cursor = 0;
        for (int i = 0; i < tags.Length; i++) {
            if (fields[cursor].HasValue) controls |= 1 << i;
            cursor += tags[i].Width;
        }
        row.WriteByte(checked((byte)controls));
        foreach (int? value in fields)
            if (value is { } number) Variable(row, number);
        _rows.Add((name, row.ToArray()));
    }

    internal int Write(List<byte[]> records) {
        int index = records.Count;
        var blocks = new List<byte[]>();
        var endings = new List<(string Name, int Count)>();
        for (int first = 0; first < _rows.Count;) {
            int last = first;
            int length = HeaderSize;
            while (last < _rows.Count && length + _rows[last].Bytes.Length + 8 + 2 * (last - first + 1) <= RecordLimit)
                length += _rows[last++].Bytes.Length;
            var header = CreateHeader();
            Number(header, 12, 1); // Index data record.
            Number(header, 24, last - first);
            using var data = new MemoryStream();
            Append(data, header);
            var positions = new List<int>();
            for (int i = first; i < last; i++) {
                positions.Add((int)data.Position);
                Append(data, _rows[i].Bytes);
            }
            blocks.Add(Finish(data, positions));
            endings.Add((_rows[last - 1].Name, last - first));
            first = last;
        }

        FlushLabels();
        if (blocks.Count > 128 || _labels.Count > 128 || _rows.Count > 12_000)
            throw new InvalidDataException("An AZW3 index exceeds the supported record or entry count.");
        using var metadata = new MemoryStream();
        byte[] meta = CreateHeader();
        Number(meta, 16, 2); // Index meta record.
        Number(meta, 24, blocks.Count);
        Number(meta, 28, 65001);
        Number(meta, 36, _rows.Count);
        Number(meta, 52, _labels.Count);
        Number(meta, 180, HeaderSize);
        Append(metadata, meta);
        int tagLength = 12 + (tags.Length + 1) * 4;
        byte[] tagx = Header("TAGX", tagLength);
        Number(tagx, 4, tagLength);
        Number(tagx, 8, 1);
        for (int i = 0; i < tags.Length; i++) {
            tagx[12 + i * 4] = tags[i].Tag;
            tagx[13 + i * 4] = tags[i].Width;
            tagx[14 + i * 4] = (byte)(1 << i);
        }
        tagx[tagLength - 1] = 1;
        Append(metadata, tagx);
        var directory = new List<int>();
        foreach ((string name, int count) in endings) {
            directory.Add((int)metadata.Position);
            byte[] nameBytes = Utf8.GetBytes(name);
            metadata.WriteByte(checked((byte)nameBytes.Length));
            Append(metadata, nameBytes);
            metadata.WriteByte((byte)(count >> 8));
            metadata.WriteByte((byte)count);
        }
        records.Add(Finish(metadata, directory));
        records.AddRange(blocks);
        records.AddRange(_labels);
        return index;
    }

    private void FlushLabels() {
        if (_labelRecord.Length == 0) return;
        Pad(_labelRecord);
        _labels.Add(_labelRecord.ToArray());
        _labelRecord.SetLength(0);
    }

    private static byte[] CreateHeader() {
        byte[] header = Header("INDX", HeaderSize);
        Number(header, 4, HeaderSize);
        Number(header, 28, -1);
        Number(header, 32, -1);
        return header;
    }

    private static byte[] Finish(MemoryStream data, List<int> positions) {
        Pad(data);
        int start = (int)data.Position;
        byte[] directory = Header("IDXT", 4 + positions.Count * 2);
        for (int i = 0; i < positions.Count; i++) Word(directory, 4 + i * 2, positions[i]);
        Append(data, directory);
        Pad(data);
        byte[] result = data.ToArray();
        Number(result, 20, start);
        return result;
    }

    private static void Pad(MemoryStream stream) {
        while ((stream.Position & 3) != 0) stream.WriteByte(0);
    }
}
