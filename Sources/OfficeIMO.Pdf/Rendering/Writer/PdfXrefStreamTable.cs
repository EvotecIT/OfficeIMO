using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>Where each object of a file is, written as a cross-reference stream (ISO 32000-1, 7.5.8).</summary>
internal sealed class PdfXrefStreamTable {
    /// <summary>The widest row: a predictor byte, the type, an eight-byte position and a four-byte index.</summary>
    internal const int MaximumEntryBytes = 14;
    private const byte InUse = 1;
    private const byte InObjectStream = 2;
    private const byte UpPredictor = 2;

    // Object 0 heads the list of free objects.
    private readonly List<(byte Type, long Position, int Index)> _entries = new() { (0, 0L, 65535) };

    /// <summary>Records the byte offset of an object that is written on its own.</summary>
    internal void SetOffset(int objectNumber, long offset) => Set(objectNumber, (InUse, offset, 0));

    /// <summary>Records the object stream that holds an object and the object's index in it.</summary>
    internal void SetMember(int objectNumber, int objectStreamNumber, int index) => Set(objectNumber, (InObjectStream, objectStreamNumber, index));

    private void Set(int objectNumber, (byte, long, int) entry) {
        while (_entries.Count <= objectNumber) _entries.Add(default);
        _entries[objectNumber] = entry;
    }

    /// <summary>Builds the bytes that end the file: the cross-reference stream, which is the next object, and its position.</summary>
    internal byte[] BuildFileEnd(long position, int catalogId, int infoId, string trailerEntries, CancellationToken cancellationToken) {
        int objectNumber = _entries.Count;
        SetOffset(objectNumber, position);
        int positionWidth = 1;
        int indexWidth = 1;
        foreach ((_, long entryPosition, int index) in _entries) {
            positionWidth = Math.Max(positionWidth, GetWidth(entryPosition));
            indexWidth = Math.Max(indexWidth, GetWidth(index));
        }

        // Neighbouring rows differ in few bytes, so each row is stored as its difference from the one above.
        int columns = 1 + positionWidth + indexWidth;
        var rows = new byte[checked(_entries.Count * (columns + 1))];
        var previous = new byte[columns];
        var current = new byte[columns];
        int target = 0;
        foreach ((byte type, long entryPosition, int index) in _entries) {
            if ((target & 0xFFFF) < columns) cancellationToken.ThrowIfCancellationRequested();
            current[0] = type;
            WriteBigEndian(current, 1, entryPosition, positionWidth);
            WriteBigEndian(current, 1 + positionWidth, index, indexWidth);
            rows[target++] = UpPredictor;
            for (int column = 0; column < columns; column++) rows[target++] = unchecked((byte)(current[column] - previous[column]));
            (previous, current) = (current, previous);
        }

        byte[] content = PdfFlateEncoder.Compress(rows, cancellationToken);
        string dictionary = "<< /Type /XRef /Size " + Format(_entries.Count) +
            " /W [1 " + Format(positionWidth) + " " + Format(indexWidth) + "]" +
            " /Root " + PdfSyntaxEscaper.IndirectReference(catalogId) +
            (infoId > 0 ? " /Info " + PdfSyntaxEscaper.IndirectReference(infoId) : string.Empty) +
            trailerEntries +
            " /Filter /FlateDecode /DecodeParms << /Predictor 12 /Columns " + Format(columns) + " >>" +
            " /Length " + Format(content.Length) + " >>";
        return PdfObjectBytes.Concat(
            PdfObjectBytes.WrapStreamObject(objectNumber, dictionary, content),
            PdfEncoding.Latin1GetBytes("startxref\n" + position.ToString(CultureInfo.InvariantCulture) + "\n%%EOF\n"));
    }

    private static string Format(int value) => value.ToString(CultureInfo.InvariantCulture);

    private static int GetWidth(long value) {
        int width = 1;
        while ((value >>= 8) != 0L) width++;
        return width;
    }

    private static void WriteBigEndian(byte[] destination, int offset, long value, int width) {
        for (int index = width - 1; index >= 0; index--) {
            destination[offset + index] = (byte)value;
            value >>= 8;
        }
    }
}
