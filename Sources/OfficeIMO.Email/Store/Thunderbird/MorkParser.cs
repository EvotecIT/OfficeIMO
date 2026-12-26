using OfficeIMO.Core.Internal;
namespace OfficeIMO.Email.Store;

/// <summary>
/// Bounded parser for the Mork text database used by Thunderbird summary (<c>.msf</c>) files.
/// It understands dictionaries (column and value atoms), tables, rows, cells, cuts, and transaction groups,
/// and keeps only the resulting tables and rows.
/// </summary>
internal sealed class MorkParser {
    private const string MagicPrefix = "// <!-- <mdb:mork:z";
    private const int MaxNestedMetaDepth = 8;

    private readonly byte[] _data;
    private readonly ThunderbirdSummaryLoadOptions _options;
    private readonly List<EmailDiagnostic> _diagnostics;
    private readonly Dictionary<string, string> _columns = new Dictionary<string, string>(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _values = new Dictionary<string, string>(StringComparer.Ordinal);
    private readonly Dictionary<MorkKey, MorkRow> _rows = new Dictionary<MorkKey, MorkRow>();
    private readonly Dictionary<MorkKey, MorkTable> _tables = new Dictionary<MorkKey, MorkTable>();
    private readonly List<MorkTable> _tableOrder = new List<MorkTable>();
    private readonly Dictionary<string, string?> _scopeById = new Dictionary<string, string?>(StringComparer.Ordinal);
    private readonly List<byte> _literal = new List<byte>();
    private int _position;

    internal MorkParser(byte[] data, ThunderbirdSummaryLoadOptions options, List<EmailDiagnostic> diagnostics) {
        _data = data;
        _options = options;
        _diagnostics = diagnostics;
    }

    internal IReadOnlyList<MorkTable> Tables => _tableOrder;

    internal IReadOnlyDictionary<MorkKey, MorkRow> Rows => _rows;

    internal void Parse(CancellationToken cancellationToken) {
        SkipBom();
        if (!StartsWith(MagicPrefix)) {
            throw Error("The data does not start with a Mork header; it is not a Thunderbird summary file.");
        }
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            SkipWhitespaceAndComments();
            if (_position >= _data.Length) return;
            byte current = _data[_position];
            switch (current) {
                case (byte)'<': ParseDictionary(); break;
                case (byte)'{': ParseTable(); break;
                case (byte)'[': ParseRow(null, null); break;
                case (byte)'@':
                    if (!ParseGroupMarker()) return;
                    break;
                default:
                    throw Error(string.Concat("Unexpected character '", Printable(current), "' at the top level of the Mork data."));
            }
        }
    }

    // --- Groups -----------------------------------------------------------------------------------------------

    /// <summary>Handles <c>@$${id{@</c> starts and <c>@$$}id}@</c> or <c>@$$}~~}@</c> ends. Returns false to stop.</summary>
    private bool ParseGroupMarker() {
        if (StartsWith("@$$}")) {
            int end = IndexOf("}@", _position + 4);
            if (end < 0) throw Error("A Mork group end marker is not terminated.");
            _position = end + 2;
            return true;
        }
        if (!StartsWith("@$${")) {
            if (StartsWith("@[")) {
                // Alias/meta section introduced in later Mork writers; it carries no table data.
                int end = IndexOf("]@", _position + 2);
                if (end < 0) throw Error("A Mork '@[' section is not terminated.");
                _position = end + 2;
                return true;
            }
            throw Error("Unexpected '@' outside a Mork group marker.");
        }
        int idStart = _position + 4;
        int idEnd = IndexOf("{@", idStart);
        if (idEnd < 0 || idEnd - idStart > 16) throw Error("A Mork group start marker is malformed.");
        string groupId = Encoding.ASCII.GetString(_data, idStart, idEnd - idStart);
        int contentStart = idEnd + 2;
        int close = FindGroupEnd(contentStart);
        // Groups do not nest: a new start marker before this group's end means this group was never committed.
        if (close < 0 || StartsWithAt("@$${", close)) {
            if (_diagnostics.Count < _options.MaxDiagnostics) _diagnostics.Add(EmailDiagnostic.ForStore("THUNDERBIRD_SUMMARY_GROUP_INCOMPLETE",
                string.Concat("Mork group ", groupId, " has no end marker; its changes were ignored, as Thunderbird does for an interrupted write."),
                OfficeDiagnosticSeverity.Warning, "offset/" + _position.ToString(CultureInfo.InvariantCulture)));
            if (close < 0) {
                _position = _data.Length;
                return false;
            }
            _position = close;
            return true;
        }
        if (StartsWithAt("@$$}~~}@", close)) {
            _position = close + 8;
            return true;
        }
        int closeIdEnd = IndexOf("}@", close + 4);
        if (closeIdEnd < 0) throw Error("A Mork group end marker is not terminated.");
        string closeId = Encoding.ASCII.GetString(_data, close + 4, closeIdEnd - close - 4);
        if (!SameGroupId(closeId, groupId)) {
            // The end marker belongs to another group, so this group was never committed under its own id.
            if (_diagnostics.Count < _options.MaxDiagnostics) _diagnostics.Add(EmailDiagnostic.ForStore("THUNDERBIRD_SUMMARY_GROUP_INCOMPLETE",
                string.Concat("Mork group ", groupId, " ends with the marker of group ", closeId, "; its changes were ignored."),
                OfficeDiagnosticSeverity.Warning, "offset/" + _position.ToString(CultureInfo.InvariantCulture)));
            _position = closeIdEnd + 2;
            return true;
        }
        _position = contentStart;
        return true;
    }

    /// <summary>Group ids are hexadecimal numbers, so <c>1</c> and <c>01</c> name the same group.</summary>
    private static bool SameGroupId(string left, string right) {
        if (ulong.TryParse(left, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out ulong leftValue) &&
            ulong.TryParse(right, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out ulong rightValue)) {
            return leftValue == rightValue;
        }
        return string.Equals(left, right, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Finds the next group end or start marker outside comments and cell values, so marker-like text inside either
    /// cannot commit or abort a group early.
    /// </summary>
    private int FindGroupEnd(int start) {
        int index = start;
        while (index < _data.Length) {
            byte current = _data[index];
            if (current == (byte)'/' && index + 1 < _data.Length && _data[index + 1] == (byte)'/') {
                while (index < _data.Length && _data[index] != (byte)'\n' && _data[index] != (byte)'\r') index++;
                continue;
            }
            if (current == (byte)'(') {
                index++;
                while (index < _data.Length && _data[index] != (byte)')') {
                    index += _data[index] == (byte)'\\' ? 2 : 1;
                }
                index++;
                continue;
            }
            if (StartsWithAt("@$$}", index) || StartsWithAt("@$${", index)) return index;
            index++;
        }
        return -1;
    }

    // --- Dictionaries -----------------------------------------------------------------------------------------

    private void ParseDictionary() {
        _position++; // '<'
        bool columnScope = false;
        while (true) {
            SkipWhitespaceAndComments();
            if (_position >= _data.Length) throw Error("A Mork dictionary is not terminated.");
            byte current = _data[_position];
            if (current == (byte)'>') { _position++; return; }
            if (current == (byte)'<') {
                // Dictionary meta, e.g. <(a=c)> selects the column atom scope.
                _position++;
                while (true) {
                    SkipWhitespaceAndComments();
                    if (_position >= _data.Length) throw Error("A Mork dictionary meta block is not terminated.");
                    if (_data[_position] == (byte)'>') { _position++; break; }
                    Expect((byte)'(');
                    string name = ReadName((byte)'=');
                    SkipWhitespaceAndComments();
                    Expect((byte)'=');
                    string value = ReadLiteral();
                    if (name == "a") columnScope = value == "c";
                }
                continue;
            }
            if (current != (byte)'(') {
                throw Error(string.Concat("Unexpected character '", Printable(current), "' in a Mork dictionary."));
            }
            _position++;
            string id = ReadHexId();
            // Writers may wrap a long line between the id and '='; whitespace after '=' belongs to the value.
            SkipWhitespaceAndComments();
            Expect((byte)'=');
            string text = ReadLiteral();
            Dictionary<string, string> target = columnScope ? _columns : _values;
            if (!target.ContainsKey(id) && _columns.Count + _values.Count >= _options.MaxAtoms) {
                throw Limit(nameof(ThunderbirdSummaryLoadOptions.MaxAtoms), _columns.Count + _values.Count + 1L, _options.MaxAtoms);
            }
            target[id] = text;
        }
    }

    // --- Tables -----------------------------------------------------------------------------------------------

    private void ParseTable() {
        _position++; // '{'
        SkipWhitespaceAndComments();
        bool cut = TryConsume((byte)'-');
        MorkKey key = ReadObjectId(null, "table");
        if (!_tables.TryGetValue(key, out MorkTable? table)) {
            if (_tables.Count >= _options.MaxTables) {
                throw Limit(nameof(ThunderbirdSummaryLoadOptions.MaxTables), _tables.Count + 1L, _options.MaxTables);
            }
            table = new MorkTable(key);
            _tables.Add(key, table);
            _tableOrder.Add(table);
        }
        if (cut) table.Clear();
        while (true) {
            SkipWhitespaceAndComments();
            if (_position >= _data.Length) throw Error("A Mork table is not terminated.");
            byte current = _data[_position];
            if (current == (byte)'}') { _position++; return; }
            if (current == (byte)'{') { ParseTableMeta(table); continue; }
            if (current == (byte)'[') {
                MorkRow row = ParseRow(key.Scope, table);
                table.Add(row.Key);
                ApplyRowPosition(table, row.Key);
                continue;
            }
            if (current == (byte)'-') {
                _position++;
                SkipWhitespaceAndComments();
                if (_position < _data.Length && _data[_position] == (byte)'[') {
                    MorkRow removed = ParseRow(key.Scope, null);
                    table.Remove(removed.Key);
                } else {
                    table.Remove(ReadObjectId(key.Scope, "row"));
                }
                continue;
            }
            if (IsHex(current)) {
                MorkKey rowKey = ReadObjectId(key.Scope, "row");
                if (!_rows.ContainsKey(rowKey)) AddRow(rowKey);
                table.Add(rowKey);
                ApplyRowPosition(table, rowKey);
                continue;
            }
            throw Error(string.Concat("Unexpected character '", Printable(current), "' in a Mork table."));
        }
    }

    /// <summary>Applies an optional <c>!hex</c> suffix, written when a row moves to another position in its table.</summary>
    private void ApplyRowPosition(MorkTable table, MorkKey row) {
        SkipWhitespaceAndComments();
        if (!TryConsume((byte)'!')) return;
        SkipWhitespaceAndComments();
        string position = ReadHexId();
        table.Move(row, ulong.Parse(position, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture));
    }

    private void ParseTableMeta(MorkTable table) {
        _position++; // '{'
        while (true) {
            SkipWhitespaceAndComments();
            if (_position >= _data.Length) throw Error("A Mork table meta block is not terminated.");
            byte current = _data[_position];
            if (current == (byte)'}') { _position++; return; }
            if (current == (byte)'[') { SkipBracketed((byte)'[', (byte)']'); continue; }
            if (current != (byte)'(') {
                throw Error(string.Concat("Unexpected character '", Printable(current), "' in a Mork table meta block."));
            }
            _position++;
            string column = ReadColumn();
            string value = ReadCellValue();
            if (column == "k") table.Kind = value;
        }
    }

    // --- Rows -------------------------------------------------------------------------------------------------

    private MorkRow ParseRow(string? defaultScope, MorkTable? owner) {
        _position++; // '['
        SkipWhitespaceAndComments();
        bool cut = TryConsume((byte)'-');
        MorkKey key = ReadObjectId(defaultScope ?? string.Empty, "row");
        if (key.Scope.Length == 0) key = new MorkKey(key.Id, ResolveUnscopedRow(key.Id));
        if (!_rows.TryGetValue(key, out MorkRow? row)) row = AddRow(key);
        if (cut) row.Cells.Clear();
        while (true) {
            SkipWhitespaceAndComments();
            if (_position >= _data.Length) throw Error("A Mork row is not terminated.");
            byte current = _data[_position];
            if (current == (byte)']') { _position++; return row; }
            if (current == (byte)'[') { SkipBracketed((byte)'[', (byte)']'); continue; }
            bool removeCell = false;
            if (current == (byte)'-') {
                removeCell = true;
                _position++;
                SkipWhitespaceAndComments();
            }
            Expect((byte)'(');
            string column = ReadColumn();
            string value = ReadCellValue();
            if (removeCell) {
                row.Cells.Remove(column);
                continue;
            }
            if (!row.Cells.ContainsKey(column)) {
                if (row.Cells.Count >= _options.MaxCellsPerRow) {
                    throw Limit(nameof(ThunderbirdSummaryLoadOptions.MaxCellsPerRow), row.Cells.Count + 1L, _options.MaxCellsPerRow);
                }
            }
            row.Cells[column] = value;
        }
    }

    private MorkRow AddRow(MorkKey key) {
        if (_rows.Count >= _options.MaxRows) {
            throw Limit(nameof(ThunderbirdSummaryLoadOptions.MaxRows), _rows.Count + 1L, _options.MaxRows);
        }
        var row = new MorkRow(key);
        _rows.Add(key, row);
        if (_scopeById.TryGetValue(key.Id, out string? known)) {
            if (known != null && !string.Equals(known, key.Scope, StringComparison.Ordinal)) _scopeById[key.Id] = null;
        } else {
            _scopeById.Add(key.Id, key.Scope);
        }
        return row;
    }

    /// <summary>
    /// Top-level rows in transaction groups usually omit their scope. Use the scope of the existing row with that
    /// identifier when it is unique; otherwise assume the summary's message scope, which is what such updates target.
    /// </summary>
    private string ResolveUnscopedRow(string id) {
        if (_scopeById.TryGetValue(id, out string? known) && known != null) return known;
        return ThunderbirdSummary.MessageRowScope;
    }

    // --- Cells ------------------------------------------------------------------------------------------------

    /// <summary>Reads a column after '(' : <c>^hex</c> or a literal name. Leaves the cursor at '^' or '='.</summary>
    private string ReadColumn() {
        if (_position < _data.Length && _data[_position] == (byte)'^') {
            _position++;
            string id = ReadHexId();
            if (_columns.TryGetValue(id, out string? name)) return name;
            AddUnresolved("column", id);
            return "^" + id;
        }
        string literal = ReadName((byte)'=', (byte)'^');
        if (literal.Length == 0) throw Error("A Mork cell has no column.");
        return literal;
    }

    /// <summary>Reads <c>^hex[:scope])</c> or <c>=literal)</c> and consumes the closing parenthesis.</summary>
    private string ReadCellValue() {
        SkipWhitespaceAndComments();
        if (_position >= _data.Length) throw Error("A Mork cell is not terminated.");
        if (_data[_position] == (byte)'=') {
            _position++;
            return ReadLiteral();
        }
        if (_data[_position] != (byte)'^') {
            throw Error(string.Concat("Unexpected character '", Printable(_data[_position]), "' in a Mork cell."));
        }
        _position++;
        string id = ReadHexId();
        bool column = false;
        if (TryConsume((byte)':')) {
            string scope = ReadName((byte)')');
            column = scope == "c";
        }
        Expect((byte)')');
        Dictionary<string, string> source = column ? _columns : _values;
        if (source.TryGetValue(id, out string? value)) return value;
        AddUnresolved(column ? "column" : "value", id);
        return string.Empty;
    }

    /// <summary>Reads literal text up to an unescaped ')' and consumes it.</summary>
    private string ReadLiteral() {
        _literal.Clear();
        while (true) {
            if (_position >= _data.Length) throw Error("A Mork value is not terminated.");
            byte current = _data[_position++];
            if (current == (byte)')') break;
            if (current == (byte)'\\') {
                if (_position >= _data.Length) throw Error("A Mork value ends in an escape character.");
                byte escaped = _data[_position++];
                if (escaped == (byte)'\r' || escaped == (byte)'\n') {
                    // Line continuation: drop the line break (CRLF counts as one).
                    if (_position < _data.Length && escaped == (byte)'\r' && _data[_position] == (byte)'\n') _position++;
                    continue;
                }
                AppendLiteral(escaped);
                continue;
            }
            if (current == (byte)'$') {
                if (_position + 1 >= _data.Length || !IsHex(_data[_position]) || !IsHex(_data[_position + 1])) {
                    throw Error("A Mork '$' escape is not followed by two hexadecimal digits.");
                }
                AppendLiteral((byte)((HexValue(_data[_position]) << 4) | HexValue(_data[_position + 1])));
                _position += 2;
                continue;
            }
            // A raw line break is value content; only a backslash before it marks a continuation.
            AppendLiteral(current);
        }
        return DecodeUtf8(_literal);
    }

    private void AppendLiteral(byte value) {
        if (_literal.Count >= _options.MaxValueBytes) {
            throw Limit(nameof(ThunderbirdSummaryLoadOptions.MaxValueBytes), _literal.Count + 1L, _options.MaxValueBytes);
        }
        _literal.Add(value);
    }

    // --- Identifiers ------------------------------------------------------------------------------------------

    private MorkKey ReadObjectId(string? defaultScope, string kind) {
        SkipWhitespaceAndComments();
        string id = ReadHexId();
        string? scope = defaultScope;
        if (TryConsume((byte)':')) {
            if (TryConsume((byte)'^')) {
                string scopeId = ReadHexId();
                if (!_columns.TryGetValue(scopeId, out scope)) {
                    AddUnresolved("scope", scopeId);
                    scope = "^" + scopeId;
                }
            } else {
                scope = ReadName((byte)'(', (byte)'[', (byte)'{', (byte)']', (byte)'}');
                if (scope.Length == 0) throw Error(string.Concat("A Mork ", kind, " identifier has an empty scope."));
            }
        }
        if (scope == null) throw Error(string.Concat("A Mork ", kind, " identifier has no scope."));
        return new MorkKey(id, scope);
    }

    private string ReadHexId() {
        int start = _position;
        while (_position < _data.Length && IsHex(_data[_position])) {
            if (_position - start >= 16) throw Error("A Mork identifier is longer than 16 hexadecimal digits.");
            _position++;
        }
        if (_position == start) throw Error("A Mork identifier was expected.");
        // Identifiers are numbers: 1, 01 and 001 name the same atom or object, so strip padding before lookups.
        int first = start;
        while (first < _position - 1 && _data[first] == (byte)'0') first++;
        return Encoding.ASCII.GetString(_data, first, _position - first).ToUpperInvariant();
    }

    private string ReadName(params byte[] terminators) {
        int start = _position;
        while (_position < _data.Length) {
            byte current = _data[_position];
            if (Array.IndexOf(terminators, current) >= 0 || current == (byte)')' || IsWhitespace(current)) break;
            if (_position - start >= 256) throw Error("A Mork name is longer than 256 bytes.");
            _position++;
        }
        return Encoding.ASCII.GetString(_data, start, _position - start);
    }

    // --- Lexical helpers --------------------------------------------------------------------------------------

    private void SkipBracketed(byte open, byte close) {
        int depth = 0;
        while (_position < _data.Length) {
            byte current = _data[_position++];
            if (current == (byte)'\\') { _position++; continue; }
            if (current == open) {
                if (++depth > MaxNestedMetaDepth) throw Error("Mork meta blocks are nested too deeply.");
            } else if (current == close && --depth == 0) {
                return;
            }
        }
        throw Error("A Mork meta block is not terminated.");
    }

    private void SkipWhitespaceAndComments() {
        while (_position < _data.Length) {
            byte current = _data[_position];
            if (IsWhitespace(current)) { _position++; continue; }
            if (current == (byte)'/' && _position + 1 < _data.Length && _data[_position + 1] == (byte)'/') {
                while (_position < _data.Length && _data[_position] != (byte)'\n' && _data[_position] != (byte)'\r') _position++;
                continue;
            }
            return;
        }
    }

    private void SkipBom() {
        if (_data.Length >= 3 && _data[0] == 0xEF && _data[1] == 0xBB && _data[2] == 0xBF) _position = 3;
    }

    private void Expect(byte value) {
        if (_position >= _data.Length) throw Error(string.Concat("Expected '", Printable(value), "' but the data ended."));
        if (_data[_position] != value) {
            throw Error(string.Concat("Expected '", Printable(value), "' but found '", Printable(_data[_position]), "'."));
        }
        _position++;
    }

    private bool TryConsume(byte value) {
        if (_position < _data.Length && _data[_position] == value) { _position++; return true; }
        return false;
    }

    private bool StartsWith(string text) => StartsWithAt(text, _position);

    private bool StartsWithAt(string text, int offset) {
        if (offset + text.Length > _data.Length) return false;
        for (int index = 0; index < text.Length; index++) {
            if (_data[offset + index] != (byte)text[index]) return false;
        }
        return true;
    }

    private int IndexOf(string text, int start) {
        for (int index = start; index <= _data.Length - text.Length; index++) {
            if (StartsWithAt(text, index)) return index;
        }
        return -1;
    }

    private void AddUnresolved(string kind, string id) {
        if (_diagnostics.Count >= _options.MaxDiagnostics) return;
        _diagnostics.Add(EmailDiagnostic.ForStore("THUNDERBIRD_SUMMARY_UNRESOLVED_ATOM",
            string.Concat("A Mork ", kind, " reference ^", id, " has no dictionary entry."),
            OfficeDiagnosticSeverity.Warning, "offset/" + _position.ToString(CultureInfo.InvariantCulture)));
    }

    private OfficeInvalidFileException Error(string message) {
        int offset = Math.Min(_position, _data.Length);
        int line = 1;
        for (int index = 0; index < offset; index++) {
            byte current = _data[index];
            if (current == (byte)'\n' ||
                current == (byte)'\r' && (index + 1 >= _data.Length || _data[index + 1] != (byte)'\n')) line++;
        }
        return new OfficeInvalidFileException(OfficeLimitOwners.Email,
            string.Concat(message, " (byte ", offset.ToString(CultureInfo.InvariantCulture), ", line ", line.ToString(CultureInfo.InvariantCulture), ")"),
            offset: offset);
    }

    private static OfficeLimitExceededException Limit(string name, long actual, long maximum) =>
        EmailStoreLimit.Exceeded(name, actual, maximum);

    private static string DecodeUtf8(List<byte> bytes) {
        if (bytes.Count == 0) return string.Empty;
        byte[] buffer = bytes.ToArray();
        try {
            return new UTF8Encoding(false, true).GetString(buffer);
        } catch (DecoderFallbackException) {
            // Older summaries can carry raw 8-bit header bytes; keep them readable instead of failing.
            return OfficeCodePages.GetEncoding(28591).GetString(buffer);
        }
    }

    private static bool IsWhitespace(byte value) =>
        value == (byte)' ' || value == (byte)'\t' || value == (byte)'\r' || value == (byte)'\n' || value == (byte)'\f';

    private static bool IsHex(byte value) =>
        value >= (byte)'0' && value <= (byte)'9' || value >= (byte)'a' && value <= (byte)'f' ||
        value >= (byte)'A' && value <= (byte)'F';

    private static int HexValue(byte value) =>
        value <= (byte)'9' ? value - '0' : (value | 0x20) - 'a' + 10;

    private static string Printable(byte value) =>
        value >= 0x20 && value < 0x7F ? ((char)value).ToString() : string.Concat("0x", value.ToString("X2", CultureInfo.InvariantCulture));
}

internal readonly struct MorkKey : IEquatable<MorkKey> {
    internal MorkKey(string id, string scope) { Id = id; Scope = scope; }
    internal string Id { get; }
    internal string Scope { get; }
    public bool Equals(MorkKey other) =>
        string.Equals(Id, other.Id, StringComparison.Ordinal) && string.Equals(Scope, other.Scope, StringComparison.Ordinal);
    public override bool Equals(object? obj) => obj is MorkKey other && Equals(other);
    public override int GetHashCode() =>
        unchecked((Id.GetHashCode() * 397) ^ Scope.GetHashCode());
}

internal sealed class MorkRow {
    internal MorkRow(MorkKey key) { Key = key; }
    internal MorkKey Key { get; }
    internal Dictionary<string, string> Cells { get; } = new Dictionary<string, string>(StringComparer.Ordinal);
}

internal sealed class MorkTable {
    private const int BlockSize = 1024;

    // A file can move every row, so the order is kept in blocks: a move changes one or two of them, not the whole table.
    private readonly List<List<MorkKey>> _blocks = new List<List<MorkKey>>();
    private Dictionary<MorkKey, List<MorkKey>> _blockOf = new Dictionary<MorkKey, List<MorkKey>>();

    internal MorkTable(MorkKey key) { Key = key; }
    internal MorkKey Key { get; }
    internal string? Kind { get; set; }

    internal void Add(MorkKey row) {
        if (!_blockOf.ContainsKey(row)) Insert(row, ulong.MaxValue);
    }

    internal bool Remove(MorkKey row) {
        if (!_blockOf.TryGetValue(row, out List<MorkKey>? block)) return false;
        _blockOf.Remove(row);
        block.Remove(row);
        if (block.Count == 0) _blocks.Remove(block);
        return true;
    }

    /// <summary>Moves a member row to a zero-based position; a position past the end moves it last.</summary>
    internal void Move(MorkKey row, ulong position) {
        if (Remove(row)) Insert(row, position);
    }

    internal void Clear() {
        _blocks.Clear();
        _blockOf = new Dictionary<MorkKey, List<MorkKey>>();
    }

    internal IEnumerable<MorkKey> Rows => _blocks.SelectMany(static block => block);

    private void Insert(MorkKey row, ulong position) {
        List<MorkKey>? block = null;
        if (position < (ulong)_blockOf.Count) {
            foreach (List<MorkKey> candidate in _blocks) {
                block = candidate;
                if (position < (ulong)candidate.Count) break;
                position -= (ulong)candidate.Count;
            }
        } else if (_blocks.Count > 0) {
            block = _blocks[_blocks.Count - 1];
            position = (ulong)block.Count;
        }
        if (block == null) {
            block = new List<MorkKey>();
            _blocks.Add(block);
            position = 0;
        }
        block.Insert((int)position, row);
        _blockOf.Add(row, block);
        if (block.Count <= BlockSize) return;
        List<MorkKey> second = block.GetRange(BlockSize / 2, block.Count - BlockSize / 2);
        block.RemoveRange(BlockSize / 2, second.Count);
        _blocks.Insert(_blocks.IndexOf(block) + 1, second);
        foreach (MorkKey moved in second) _blockOf[moved] = second;
    }
}
