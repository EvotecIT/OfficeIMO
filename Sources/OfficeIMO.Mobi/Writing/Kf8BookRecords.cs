using System.Globalization;
using static OfficeIMO.Mobi.Kf8Binary;

namespace OfficeIMO.Mobi;

internal static class Kf8BookRecords {
    internal static byte[] MainHeader(string title, string language, IEnumerable<(int Id, byte[] Value)> metadata,
        int length, int textRecords, int firstResource, int fdst, int flowCount, int fcis, int flis,
        int navigation, int fragment, int skeleton) {
        const int mobiLength = 264;
        byte[] name = Utf8.GetBytes(title);
        if (name.Length > 16_384) throw new InvalidDataException("The AZW3 title exceeds 16,384 UTF-8 bytes.");
        var fields = metadata.ToArray();
        int exthLength = checked(12 + fields.Sum(field => 8 + field.Value.Length));
        if (exthLength > 1024 * 1024 || fields.Length > 1024)
            throw new InvalidDataException("AZW3 metadata exceeds the supported EXTH limits.");
        int exthStart = 16 + mobiLength;
        int nameStart = exthStart + Align4(exthLength);
        var header = new byte[nameStart + Align4(name.Length + 2)];
        Word(header, 0, 2); // PalmDOC compression, with encryption type left at zero.
        Number(header, 4, length);
        Word(header, 8, textRecords);
        Word(header, 10, TextRecordSize);

        Header("MOBI", 4).CopyTo(header, 16);
        Number(header, 20, mobiLength);
        Number(header, 24, 2); // Book.
        Number(header, 28, 65001);
        Number(header, 32, StableId(name, length));
        Number(header, 36, 8);
        for (int offset = 40; offset < 80; offset += 4) Number(header, offset, -1);
        Number(header, 80, textRecords + 2); // First non-book/text auxiliary record.
        Number(header, 84, nameStart);
        Number(header, 88, name.Length);
        Number(header, 92, Locale(language));
        Number(header, 104, 8);
        Number(header, 108, firstResource);
        Number(header, 128, 0x50); // EXTH present.
        Number(header, 164, -1);
        Number(header, 168, -1); // No DRM offset.
        Number(header, 192, fdst);
        Number(header, 196, flowCount);
        Number(header, 200, fcis);
        Number(header, 204, 1);
        Number(header, 208, flis);
        Number(header, 212, 1);
        Number(header, 224, -1);
        Number(header, 232, -1);
        Number(header, 236, -1);
        Word(header, 242, 1); // UTF-8 overlap field is present on every text record.
        Number(header, 244, navigation);
        Number(header, 248, fragment);
        Number(header, 252, skeleton);
        Number(header, 256, -1);
        Number(header, 260, -1); // No guide index.
        Number(header, 264, -1);
        Number(header, 272, -1);

        Header("EXTH", 4).CopyTo(header, exthStart);
        Number(header, exthStart + 4, exthLength);
        Number(header, exthStart + 8, fields.Length);
        int cursor = exthStart + 12;
        foreach ((int id, byte[] value) in fields) {
            Number(header, cursor, id);
            Number(header, cursor + 4, 8 + value.Length);
            value.CopyTo(header, cursor + 8);
            cursor += 8 + value.Length;
        }
        name.CopyTo(header, nameStart);
        return header;
    }

    private static int Align4(int value) => (value + 3) & ~3;

    private static int StableId(byte[] name, int length) {
        uint hash = unchecked(2166136261U ^ (uint)length);
        foreach (byte value in name) hash = unchecked((hash ^ value) * 16777619);
        return (int)(hash & 0x7fffffff);
    }

    private static int Locale(string language) {
        try {
            int locale = CultureInfo.GetCultureInfo(language).LCID;
            return locale == 4096 ? 0 : locale & 0x3ff;
        } catch (CultureNotFoundException) {
            return 0;
        }
    }

    internal static byte[] Fdst(IReadOnlyList<int> ends) {
        byte[] data = Header("FDST", 12 + ends.Count * 8);
        Number(data, 4, 12);
        Number(data, 8, ends.Count);
        int start = 0;
        for (int i = 0; i < ends.Count; i++) {
            Number(data, 12 + i * 8, start);
            Number(data, 16 + i * 8, ends[i]);
            start = ends[i];
        }
        return data;
    }

    internal static byte[] Flis() {
        byte[] data = Header("FLIS", 36);
        Number(data, 4, 8);
        Word(data, 8, 65);
        Number(data, 16, -1);
        Word(data, 20, 1);
        Word(data, 22, 3);
        Number(data, 24, 3);
        Number(data, 28, 1);
        Number(data, 32, -1);
        return data;
    }

    internal static byte[] Fcis(int textLength) {
        byte[] data = Header("FCIS", 44);
        Number(data, 4, 20);
        Number(data, 8, 16);
        Number(data, 12, 1);
        Number(data, 20, textLength);
        Number(data, 28, 32);
        Number(data, 32, 8);
        Word(data, 36, 1);
        Word(data, 38, 1);
        return data;
    }

    internal static int AddTextRecords(List<byte[]> records, byte[] text, CancellationToken token) {
        int initialCount = records.Count;
        for (int offset = 0; offset < text.Length;) {
            token.ThrowIfCancellationRequested();
            int length = Math.Min(TextRecordSize, text.Length - offset);
            while (offset + length < text.Length && (text[offset + length] & 0xc0) == 0x80) length--;
            byte[] compressed = PalmDocEncoder.Compress(text.AsSpan(offset, length));
            Array.Resize(ref compressed, compressed.Length + 1); // No overlap after splitting on a UTF-8 boundary.
            records.Add(compressed);
            offset += length;
        }
        return records.Count - initialCount;
    }
}
