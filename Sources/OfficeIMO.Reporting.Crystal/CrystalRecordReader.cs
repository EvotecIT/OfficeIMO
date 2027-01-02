using System.Text;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads masked fields and nested records within one bounded record payload.</summary>
internal sealed class CrystalRecordReader {
    private static readonly UTF8Encoding TextEncoding = new(false, true);
    private readonly byte[] _bytes;
    private readonly int _end;
    private readonly byte _mask;
    private int _position;

    internal CrystalRecordReader(byte[] bytes) : this(bytes, 0, bytes.Length, 0) { }

    private CrystalRecordReader(byte[] bytes, int position, int end, byte mask) {
        _bytes = bytes;
        _position = position;
        _end = end;
        _mask = mask;
    }

    internal int Remaining => _end - _position;
    internal int Position => _position;

    // An independent cursor over this frame. Speculative reads cannot consume the next declaration.
    internal CrystalRecordReader Fork() => new(_bytes, _position, _end, _mask);

    internal CrystalRecordReader ReadRecord(out ushort type, out ushort? schema) {
        if (!CrystalRecordFrame.TryRead(_bytes, _position, Remaining, _mask, out var frame)) {
            throw new InvalidDataException("A Crystal record is truncated or malformed.");
        }
        int start = _position + frame.HeaderLength;
        _position += (int)frame.Length;
        type = frame.Type;
        schema = frame.Schema;
        return new CrystalRecordReader(_bytes, start, _position, frame.Mask);
    }

    internal CrystalRecordReader ReadRecord(ushort expectedType, ushort expectedSchema) {
        var result = ReadRecord(out ushort type, out ushort? schema);
        if (type != expectedType || schema != expectedSchema) {
            throw new NotSupportedException($"Expected Crystal record {expectedType:x4} with schema {expectedSchema:x4}.");
        }
        return result;
    }

    // Saved reports leave empty marker records where later versions keep optional settings.
    internal bool SkipEmptyRecord(ushort expectedType) {
        if (!CrystalRecordFrame.TryRead(_bytes, _position, Remaining, _mask, out var frame)
            || frame.Type != expectedType || frame.Schema != 0x0700 || frame.PayloadLength != 0) return false;
        _position += frame.HeaderLength;
        return true;
    }

    internal void Skip(int count) {
        EnsureAvailable(count);
        _position += count;
    }

    internal int ReadInt32() {
        uint value = ReadUnsigned(4);
        if (value > int.MaxValue) throw new InvalidDataException("A Crystal record integer exceeds the supported range.");
        return (int)value;
    }
    internal int ReadSignedInt32() => unchecked((int)ReadUnsigned(4));
    internal int ReadUInt16() => (int)ReadUnsigned(2);
    internal byte ReadByte() => (byte)ReadUnsigned(1);

    internal double ReadDouble() {
        long bits = ((long)ReadSignedInt32() << 32) | (uint)ReadSignedInt32();
        return BitConverter.Int64BitsToDouble(bits);
    }

    internal double ReadNumberInHundredths() => ReadDouble() / 100;

    internal byte[] ReadBytes(int count) {
        EnsureAvailable(count);
        var result = new byte[count];
        for (int i = 0; i < result.Length; i++) result[i] = (byte)(_bytes[_position++] ^ _mask);
        return result;
    }

    internal byte PeekByte(int offset) {
        if (offset < 0) throw new ArgumentOutOfRangeException(nameof(offset));
        EnsureAvailable(checked(offset + 1));
        return (byte)(_bytes[_position + offset] ^ _mask);
    }

    internal bool Matches(byte[] expected) {
        return Remaining == expected.Length && Consume(expected);
    }

    internal bool Consume(byte[] expected) {
        if (Remaining < expected.Length) return false;
        foreach (byte value in expected) {
            if (ReadUnsigned(1) != value) return false;
        }
        return true;
    }

    internal int ReadWideNarrow() {
        int first = ReadUInt16();
        return (first & 0x8000) == 0 ? first : ((first & 0x7fff) << 16) | ReadUInt16();
    }

    internal int ReadNarrow() {
        int first = ReadByte();
        return (first & 0x80) == 0 ? first : ((first & 0x7f) << 8) | ReadByte();
    }

    // A long declared name can be referenced by many short, invalid aliases.
    // Charge comparisons to the names on the wire without building prefixed copies.
    internal static bool MatchesName(string? reference, string prefix, string? declared) =>
        reference is not null && declared is not null && reference.Length - prefix.Length == declared.Length
        && reference.StartsWith(prefix, StringComparison.Ordinal) && reference.EndsWith(declared, StringComparison.Ordinal);

    internal (string Name, int Pool, int Index) ReadReference(int limit, ref int remaining) =>
        (ReadName(limit, ref remaining), ReadNarrow(), ReadUInt16());

    internal bool TryReadEmbeddedFieldReference(int characterLimit, ref int remainingCharacters,
        out (string Name, int Pool, int Index) field) {
        field = default;
        if (!TryReadEmbeddedFieldMetadata(out int pool, out int index)) return false;
        field = (ReadName(characterLimit, ref remainingCharacters), pool, index);
        Skip(Remaining);
        return true;
    }

    internal bool TryReadEmbeddedFieldMetadata(out int pool, out int index) {
        int start = _position;
        pool = index = 0;
        try {
            int nameLength = ReadInt32();
            if (nameLength < 1) return false;
            Skip(nameLength - 1);
            if (ReadUnsigned(1) != 0) return false;
            pool = ReadNarrow();
            index = ReadUInt16();
            return Remaining == 13 && Consume([0, 0, 0, 0, 0, 0, 0, 0, 0, 0])
                && ReadUInt16() == index && ReadNarrow() == pool && Remaining == 0;
        } finally {
            _position = start;
        }
    }

    internal (string Name, int Index, int Width, int Height, bool Thumbnail) ReadPictureBinding(int limit, ref int remaining, bool allowThumbnail = false) {
        string name = ReadName(limit, ref remaining);
        int pool = ReadNarrow();
        int index = ReadUInt16();
        int width = ReadUInt16();
        int height = ReadUInt16();
        bool thumbnail = allowThumbnail && width == 60 && height == 60 && Remaining == 10 && PeekByte(2) == 1;
        if (pool != 0 || width == 0 || height == 0 || !(thumbnail ? Matches([0, 0, 1, 17, 0, 1, 0, 0, 1, 17])
            : Matches([0, 0, 0, 1, 0, 1, 0, 0, 0, 1]))) {
            throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", "Contents", "The report picture has an unsupported field binding.");
        }
        return (name, index, width, height, thumbnail);
    }

    internal bool TryReadFieldObjectReference(int characterLimit, ref int remainingCharacters,
        out (string Name, int Pool, int Index) field, out int highlightCount) {
        field = (ReadName(characterLimit, ref remainingCharacters), ReadNarrow(), ReadUInt16());
        highlightCount = ReadUInt16();
        return ReadUInt16() == highlightCount && ReadUInt16() == 0
            && ReadUInt16() == field.Index && ReadNarrow() == field.Pool;
    }

    internal string ReadName(int characterLimit, ref int remainingCharacters, bool utf8Text = false, bool allowTab = false) =>
        ReadNameValue(ReadInt32(), characterLimit, ref remainingCharacters, utf8Text, allowTab);

    internal string ReadNameValue(int count, int characterLimit, ref int remainingCharacters, bool utf8Text = false, bool allowTab = false) {
        if (count < 1) throw new InvalidDataException("A Crystal field name is missing its terminator.");
        EnsureAvailable(count);
        if (count - 1 > remainingCharacters) {
            throw OfficeInspectionLimit.Exceeded("crystal-saved-data", nameof(LegacyImportLimits.MaxTextCharacters), characterLimit);
        }
        remainingCharacters -= count - 1;
        string text = ReadUtf8Text(count - 1);
        // Names and references are single-line values in any language. Literal text can also carry line breaks.
        if (!utf8Text && text.Any(character => char.IsControl(character) && !(allowTab && character == '\t'))) {
            throw new NotSupportedException("The Crystal field name contains a control character.");
        }
        return text;
    }

    private string ReadUtf8Text(int byteCount) {
        byte[] source = ReadBytes(byteCount);
        if (ReadUnsigned(1) != 0) throw new InvalidDataException("Crystal text is missing its terminator.");
        string text;
        try {
            text = TextEncoding.GetString(source);
        } catch (DecoderFallbackException exception) {
            throw new NotSupportedException("Crystal text is outside the qualified UTF-8 profile.", exception);
        }
        if (text.Any(character => char.IsControl(character) && character is not ('\t' or '\n' or '\r'))) {
            throw new NotSupportedException("Crystal text contains an unsupported control character.");
        }
        return text;
    }

    private uint ReadUnsigned(int width) {
        EnsureAvailable(width);
        uint value = 0;
        for (int i = 0; i < width; i++) {
            value = (value << 8) | (uint)(_bytes[_position++] ^ _mask);
        }
        return value;
    }

    private void EnsureAvailable(int count) {
        if (count < 0 || count > Remaining) throw new InvalidDataException("A Crystal record field exceeds its payload bounds.");
    }
}
