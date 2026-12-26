namespace OfficeIMO.BrowserData;

internal enum SqliteAffinity { Blob, Text, Numeric, Integer, Real }

internal sealed class SqliteColumn {
    internal SqliteColumn(string name, string type) {
        (Name, Type) = (name, type.ToUpperInvariant());
        // https://www.sqlite.org/datatype3.html#determination_of_column_affinity
        Affinity = Has("INT") ? SqliteAffinity.Integer : Has("CHAR") || Has("CLOB") || Has("TEXT") ? SqliteAffinity.Text
            : Has("BLOB") || Type.Length == 0 ? SqliteAffinity.Blob : Has("REAL") || Has("FLOA") || Has("DOUB") ? SqliteAffinity.Real : SqliteAffinity.Numeric;
    }

    private bool Has(string part) => Type.IndexOf(part, StringComparison.Ordinal) >= 0;

    internal string Name { get; }
    internal string Type { get; }
    internal SqliteAffinity Affinity { get; }

    /// <summary>Place in the stored rows, or -1 for a calculated column.</summary>
    internal int Position { get; set; }

    internal object? Default => _default?.Invoke();
    private Func<object?>? _default;

    internal void SetDefault(IReadOnlyList<SqliteToken> expression) {
        // Read only when a row lacks the column, so a default this can't work out doesn't matter otherwise.
        _default = () => Constant(expression);
    }

    private object? Constant(IReadOnlyList<SqliteToken> tokens) {
        int start = 0, end = tokens.Count;
        while (end - start > 2 && tokens[start].Is("(") && tokens[end - 1].Is(")")) (start, end) = (start + 1, end - 1);
        bool isNegative = end - start == 2 && tokens[start].Is("-");
        if (isNegative || end - start == 2 && tokens[start].Is("+")) start++;
        if (end - start != 1) throw Unknown();
        SqliteToken token = tokens[start];
        if (token.IsNumber) {
            string digits = token.Text.Replace("_", string.Empty);
            if (digits.StartsWith("0x", StringComparison.OrdinalIgnoreCase)) {
                return long.TryParse(digits.Substring(2), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out long hex)
                    ? Converted(isNegative ? -hex : hex) : throw Unknown();
            }
            if (long.TryParse((isNegative ? "-" : string.Empty) + digits, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long whole)) return Converted(whole);
            return double.TryParse(digits, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) ? Converted(isNegative ? -number : number) : throw Unknown();
        }
        if (isNegative) throw Unknown();
        if (token.IsQuoted) return Converted(token.Text);
        return token.Is("NULL") ? null : token.Is("TRUE") ? Converted(1L) : token.Is("FALSE") ? Converted(0L) : throw Unknown();

        NotSupportedException Unknown() => new($"The default of the column '{Name}' is an expression this library can't work out.");
    }

    private object Converted(object value) {
        switch (Affinity) {
            case SqliteAffinity.Text when value is long whole:
                return whole.ToString(CultureInfo.InvariantCulture);
            case SqliteAffinity.Text when value is double number:
                string text = number.ToString("G15", CultureInfo.InvariantCulture);
                return text.IndexOfAny(new[] { '.', 'E' }) < 0 ? text + ".0" : text;
            case SqliteAffinity.Integer or SqliteAffinity.Numeric or SqliteAffinity.Real when value is string written:
                if (long.TryParse(written.Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long parsed)) value = parsed;
                else if (double.TryParse(written.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double real)) value = real;
                break;
        }
        if (value is long integer && Affinity == SqliteAffinity.Real) return (double)integer;
        return value is double exact && Affinity is SqliteAffinity.Integer or SqliteAffinity.Numeric && Math.Floor(exact) == exact && Math.Abs(exact) < 1e15
            ? (long)exact : value;
    }
}

internal readonly struct SqliteToken {
    internal SqliteToken(string text, bool isQuoted = false, bool isNumber = false) => (Text, IsQuoted, IsNumber) = (text, isQuoted, isNumber);

    internal string Text { get; }
    internal bool IsQuoted { get; }
    internal bool IsNumber { get; }

    internal bool Is(string keyword) => !IsQuoted && string.Equals(Text, keyword, StringComparison.OrdinalIgnoreCase);

    internal bool IsAny(params string[] keywords) => keywords.Any(Is);
}

/// <summary>A table and the layout of its rows, taken from the statement that made it.</summary>
internal sealed class SqliteTable {
    /// <summary>The table that lists all others.</summary>
    internal static readonly SqliteTable Schema = new("sqlite_schema", 1, "CREATE TABLE sqlite_schema(type text,name text,tbl_name text,rootpage int,sql text)");

    private readonly string _sql;
    private List<SqliteColumn>? _columns;
    private Dictionary<string, int> _names = new(StringComparer.OrdinalIgnoreCase);
    private bool _hasRowId = true;
    private int _rowIdColumn = -1;

    internal SqliteTable(string name, uint rootPage, string sql) => (Name, RootPage, _sql) = (name, rootPage, sql);

    internal string Name { get; }
    internal uint RootPage { get; }

    /// <summary>False for a table declared WITHOUT ROWID, which is stored in the order of its primary key.</summary>
    internal bool HasRowId {
        get {
            Parse();
            return _hasRowId;
        }
    }

    /// <summary>The column that is another name for the row id, or -1.</summary>
    internal int RowIdColumn {
        get {
            Parse();
            return _rowIdColumn;
        }
    }

    internal IReadOnlyList<SqliteColumn> Columns {
        get {
            Parse();
            return _columns!;
        }
    }

    internal int IndexOf(string column) {
        Parse();
        return _names.TryGetValue(column, out int index) ? index : -1;
    }

    // Other tables of the database may use what this can't read, so a statement is looked at when its table is needed.
    private void Parse() {
        if (_columns != null) return;
        List<SqliteToken> tokens = Tokens(_sql);
        int open = tokens.FindIndex(static token => token.Is("("));
        if (open < 0) throw Unreadable();
        var columns = new List<SqliteColumn>();
        var virtualColumns = new HashSet<SqliteColumn>();
        var key = new List<string>();
        int rowIdColumn = -1, position = open + 1;
        while (position < tokens.Count) {
            int end = End(tokens, position);
            if (end == position) throw Unreadable();
            List<SqliteToken> item = tokens.GetRange(position, end - position);
            if (item[0].IsAny("CONSTRAINT", "PRIMARY", "UNIQUE", "CHECK", "FOREIGN")) {
                for (int index = 0; index + 2 < item.Count; index = After(item, index)) {
                    if (!item[index].Is("PRIMARY") || !item[index + 1].Is("KEY")) continue;
                    key = KeyColumns(item, index + 3);
                }
            } else {
                SqliteColumn column = Column(item, out bool isKey, out bool isRowId, out bool isVirtual);
                if (isKey) key.Add(column.Name);
                if (isRowId) rowIdColumn = columns.Count;
                if (isVirtual) virtualColumns.Add(column);
                columns.Add(column);
            }
            position = end + 1;
            if (end >= tokens.Count) throw Unreadable();
            if (tokens[end].Is(")")) break;
        }
        bool hasRowId = !Enumerable.Range(position, Math.Max(0, tokens.Count - position - 1)).Any(index => tokens[index].Is("WITHOUT") && tokens[index + 1].Is("ROWID"));
        var names = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int index = 0; index < columns.Count; index++) names[columns[index].Name] = index;
        if (names.Count != columns.Count) throw Unreadable();

        int stored = 0;
        foreach (SqliteColumn column in columns) column.Position = -1;
        if (hasRowId) {
            if (rowIdColumn < 0 && key.Count == 1 && names.TryGetValue(key[0], out int only) && columns[only].Type == "INTEGER" && !_keyIsInColumn) rowIdColumn = only;
        } else {
            // Rows start with the columns of the primary key, in its order.
            rowIdColumn = -1;
            foreach (string name in key) {
                if (!names.TryGetValue(name, out int index) || columns[index].Position >= 0) throw Unreadable();
                columns[index].Position = stored++;
            }
        }
        foreach (SqliteColumn column in columns)
            if (column.Position < 0 && !virtualColumns.Contains(column)) column.Position = stored++;
        (_names, _hasRowId, _rowIdColumn, _columns) = (names, hasRowId, rowIdColumn, columns);
    }

    private bool _keyIsInColumn;

    private NotSupportedException Unreadable() => new($"The table '{Name}' is defined in a way this library can't read.");

    private SqliteColumn Column(List<SqliteToken> item, out bool isKey, out bool isRowId, out bool isVirtual) {
        (isKey, isRowId, isVirtual) = (false, false, false);
        int index = 1;
        var type = new List<string>();
        while (index < item.Count && !(item[index].IsAny("CONSTRAINT", "PRIMARY", "NOT", "NULL", "UNIQUE", "CHECK", "DEFAULT", "COLLATE", "REFERENCES", "GENERATED", "AS"))) {
            int after = After(item, index);
            type.AddRange(item.GetRange(index, after - index).Select(static token => token.Text));
            index = after;
        }
        var column = new SqliteColumn(item[0].Text, string.Join(" ", type));
        for (; index < item.Count; index = After(item, index)) {
            SqliteToken token = item[index];
            if (token.Is("PRIMARY")) {
                isKey = _keyIsInColumn = true;
                // For historical reasons a descending key is an ordinary column.
                isRowId = column.Type == "INTEGER" && !(index + 2 < item.Count && item[index + 2].Is("DESC"));
            } else if (token.Is("DEFAULT") && index + 1 < item.Count) {
                int start = index + 1, end = item[start].IsAny("-", "+") ? start + 2 : After(item, start);
                column.SetDefault(item.GetRange(start, Math.Min(end, item.Count) - start));
                index = start;
            } else if (token.Is("AS")) {
                if (index + 1 >= item.Count || !item[index + 1].Is("(")) throw Unreadable();
                int after = After(item, index + 1);
                isVirtual = !(after < item.Count && item[after].Is("STORED"));
            }
        }
        return column;
    }

    private static List<string> KeyColumns(List<SqliteToken> item, int start) {
        var names = new List<string>();
        for (bool isName = true; start < item.Count && !item[start].Is(")"); start = After(item, start)) {
            if (isName) names.Add(item[start].Text);
            isName = item[start].Is(",");
        }
        return names;
    }

    /// <summary>The comma or parenthesis that ends the item at <paramref name="position"/>.</summary>
    private static int End(List<SqliteToken> tokens, int position) {
        while (position < tokens.Count && !tokens[position].IsAny(",", ")")) position = After(tokens, position);
        return position;
    }

    /// <summary>The place after a token, or after everything in the parentheses it opens. After the last token it stays there.</summary>
    private static int After(List<SqliteToken> tokens, int position) {
        if (position >= tokens.Count) return tokens.Count;
        int depth = 0;
        do {
            if (tokens[position].Is("(")) depth++;
            else if (tokens[position].Is(")")) depth--;
            position++;
        } while (depth > 0 && position < tokens.Count);
        return position;
    }

    private static List<SqliteToken> Tokens(string sql) {
        var tokens = new List<SqliteToken>();
        for (int position = 0; position < sql.Length;) {
            char character = sql[position];
            int start = position;
            if (char.IsWhiteSpace(character)) position++;
            else if (character == '-' && Next('-')) position = Before(sql.IndexOf('\n', position));
            else if (character == '/' && Next('*')) {
                int end = sql.IndexOf("*/", position + 2, StringComparison.Ordinal);
                position = end < 0 ? sql.Length : end + 2;
            } else if (character is '"' or '\'' or '`' or '[') {
                char close = character == '[' ? ']' : character;
                var text = new StringBuilder();
                for (position++; position < sql.Length; position++) {
                    if (sql[position] != close) text.Append(sql[position]);
                    else if (close != ']' && Next(close)) text.Append(sql[position++]);
                    else break;
                }
                position++;
                tokens.Add(new SqliteToken(text.ToString(), isQuoted: true));
            } else if (character is >= '0' and <= '9' || character == '.' && position + 1 < sql.Length && sql[position + 1] is >= '0' and <= '9') {
                bool isHex = character == '0' && (Next('x') || Next('X'));
                while (position < sql.Length && (IsWord(sql[position]) || sql[position] == '.' || sql[position] is '+' or '-' && sql[position - 1] is 'e' or 'E' && !isHex)) position++;
                tokens.Add(new SqliteToken(sql.Substring(start, position - start), isNumber: true));
            } else if (IsWord(character)) {
                while (position < sql.Length && IsWord(sql[position])) position++;
                tokens.Add(new SqliteToken(sql.Substring(start, position - start)));
            } else {
                position++;
                tokens.Add(new SqliteToken(character.ToString()));
            }

            bool Next(char expected) => position + 1 < sql.Length && sql[position + 1] == expected;
        }
        return tokens;

        int Before(int found) => found < 0 ? sql.Length : found;
    }

    private static bool IsWord(char character) => character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '_' or '$' or >= '\u0080';
}
