using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>
/// Encoded formulas by shape: the formula text without the rows and columns of its cell references. Formulas that are filled
/// down a sheet share one shape, so only the first one is parsed, and the others get their own rows and columns.
/// </summary>
/// <remarks>
/// A shape is kept only when putting the references of its first formula into it gives the encoded bytes of that formula.
/// References this class doesn't read, such as whole rows, stay in the text of the shape or keep the formula from having one.
/// </remarks>
internal sealed class XlsbFormulaShapes {
    private const int MaximumShapes = 4_096, MaximumCharacters = 1_024;
    private const char Marker = '\u0001';
    private const int PayloadHeader = 6; // the flags and the token length in front of the tokens

    private readonly Dictionary<int, Shape> _shapes = new();
    private readonly List<Reference> _references = new();
    private char[] _key = new char[256];
    private int _keyLength, _hash;

    /// <summary>Forgets the shapes, for when the names that formulas refer to get other positions.</summary>
    internal void Clear() => _shapes.Clear();

    /// <summary>Reads the shape of a formula. The next <see cref="TryEncode"/> or <see cref="Add"/> is about this formula.</summary>
    internal bool TryRead(string text, int sheetIndex, bool arrayFormula, byte resultClass) {
        _references.Clear();
        _keyLength = 0;
        if (text.Length > MaximumCharacters) return false;
        // At most two characters stand for a reference, which has at least two.
        if (_key.Length < text.Length + 3) _key = new char[MaximumCharacters + 3];
        Append((char)(sheetIndex + 1));
        Append((char)resultClass);
        Append(arrayFormula ? '1' : '0');
        int position = 0;
        while (position < text.Length) {
            char current = text[position];
            if (current is '[' or Marker) return false; // tables and other workbooks
            if (current is '"' or '\'') {
                int start = position++;
                while (position < text.Length && text[position] != current) {
                    if (current == '\'' && text[position] == '[' || text[position] == Marker) return false;
                    position++;
                }
                if (position++ >= text.Length) return false;
                AppendText(text, start, position);
                continue;
            }
            if (!IsWordPart(current)) {
                Append(current);
                position++;
                continue;
            }
            int end = position + 1;
            while (end < text.Length && IsWordPart(text[end])) end++;
            char next = end < text.Length ? text[end] : '\0';
            if (char.IsWhiteSpace(next)) {
                int behind = end;
                while (behind < text.Length && char.IsWhiteSpace(text[behind])) behind++;
                if (behind < text.Length && text[behind] == '(') return false; // LOG10 (5) or A1 (A1:B2)
            }
            if (next is '(' or '!' || !TryReadCell(text, position, end, out Cell first)) {
                AppendText(text, position, end);
                position = end;
                continue;
            }
            Append(first);
            position = end;
            if (next != ':') {
                _references.Add(new Reference(first, first, false));
                continue;
            }
            int second = end + 1, last = second;
            while (last < text.Length && IsWordPart(text[last])) last++;
            if (last < text.Length && text[last] == '!') return false; // the first word is a sheet, as in A1:End!A1
            if (last < text.Length && text[last] == '(' || !TryReadCell(text, second, last, out Cell other)) {
                _references.Add(new Reference(first, first, false));
                continue;
            }
            // The encoder puts corners in order and may treat a single cell, a whole row or a whole column in its own way.
            if (first.Row > other.Row || first.Column > other.Column || first.Row == other.Row && first.Column == other.Column
                || first.Row == 1 && other.Row == ExcelA1.MaxRows || first.Column == 1 && other.Column == ExcelA1.MaxColumns) return false;
            Append(':');
            Append(other);
            _references.Add(new Reference(first, other, true));
            position = last;
        }
        _hash = 17;
        for (int index = 0; index < _keyLength; index++) _hash = unchecked(_hash * 31 + _key[index]);
        return true;
    }

    internal bool TryEncode(out byte[] payload) {
        payload = Array.Empty<byte>();
        if (!_shapes.TryGetValue(_hash, out Shape? shape) || shape.Key.Length != _keyLength) return false;
        for (int index = 0; index < _keyLength; index++) if (shape.Key[index] != _key[index]) return false;
        payload = Fill(shape.Payload, shape.Slots);
        return true;
    }

    internal void Add(byte[] payload, int tokenLength) {
        if (_shapes.Count == MaximumShapes || _shapes.ContainsKey(_hash)) return;
        // Operands have the same order in the tokens as in the text.
        var slots = new List<int>(_references.Count);
        bool matches = true;
        XlsbFormulaTokenScanner.Visit(payload, PayloadHeader, tokenLength, (_, token, operand) => {
            int kind = token >= 0x20 ? token & 0x1F : 0;
            if (kind is not (0x04 or 0x05 or 0x1A or 0x1B)) return;
            if (slots.Count >= _references.Count || _references[slots.Count].IsArea != (kind is 0x05 or 0x1B)) matches = false;
            slots.Add(kind is 0x1A or 0x1B ? operand + 2 : operand); // behind the sheet
        });
        if (!matches || slots.Count != _references.Count) return;
        int[] offsets = slots.ToArray();
        if (Fill(payload, offsets).AsSpan().SequenceEqual(payload)) _shapes.Add(_hash, new Shape(new string(_key, 0, _keyLength), payload, offsets));
    }

    private byte[] Fill(byte[] template, int[] slots) {
        var payload = (byte[])template.Clone();
        for (int index = 0; index < slots.Length; index++) {
            Reference reference = _references[index];
            int offset = slots[index];
            XlsbFormulaTokenScanner.WriteUInt32(payload, offset, (uint)(reference.First.Row - 1));
            offset += 4;
            if (reference.IsArea) {
                XlsbFormulaTokenScanner.WriteUInt32(payload, offset, (uint)(reference.Last.Row - 1));
                offset += 4;
            }
            WriteColumn(payload, offset, reference.First);
            if (reference.IsArea) WriteColumn(payload, offset + 2, reference.Last);
        }
        return payload;
    }

    private static void WriteColumn(byte[] payload, int offset, Cell cell) {
        int bits = cell.Column - 1 | (cell.ColumnAbsolute ? 0 : 0x4000) | (cell.RowAbsolute ? 0 : 0x8000);
        payload[offset] = (byte)bits;
        payload[offset + 1] = (byte)(bits >> 8);
    }

    // Everything that could belong to a name, so that a reference is never read out of the middle of one.
    private static bool IsWordPart(char value) =>
        value is >= '0' and <= '9' or >= 'A' and <= 'Z' or >= 'a' and <= 'z' or '$' or '_' or '.' or '\\' or '?' || value > '\u007F' && !char.IsWhiteSpace(value);

    private static bool TryReadCell(string text, int start, int end, out Cell cell) {
        cell = default;
        int position = start, row = 0, column = 0;
        bool columnAbsolute = position < end && text[position] == '$';
        if (columnAbsolute) position++;
        for (int letters = 0; position < end && (text[position] | 0x20) is >= 'a' and <= 'z'; position++) {
            if (++letters > 3) return false;
            column = column * 26 + (text[position] | 0x20) - 'a' + 1;
        }
        bool rowAbsolute = position < end && text[position] == '$';
        if (rowAbsolute) position++;
        if (position == end || end - position > 7 || text[position] == '0') return false;
        for (; position < end; position++) {
            if (text[position] is < '0' or > '9') return false;
            row = row * 10 + text[position] - '0';
        }
        if (column is < 1 or > ExcelA1.MaxColumns || row > ExcelA1.MaxRows) return false;
        cell = new Cell(row, column, rowAbsolute, columnAbsolute);
        return true;
    }

    private void Append(char value) => _key[_keyLength++] = value;

    private void Append(Cell cell) {
        Append(Marker);
        Append((char)('0' + (cell.RowAbsolute ? 1 : 0) + (cell.ColumnAbsolute ? 2 : 0)));
    }

    private void AppendText(string text, int start, int end) {
        text.CopyTo(start, _key, _keyLength, end - start);
        _keyLength += end - start;
    }

    private readonly record struct Cell(int Row, int Column, bool RowAbsolute, bool ColumnAbsolute);
    private readonly record struct Reference(Cell First, Cell Last, bool IsArea);
    private sealed record Shape(string Key, byte[] Payload, int[] Slots);
}
