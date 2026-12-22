using Mz = Meziantou.Framework.Toml;
using OfficeIMO.Toml;

namespace OfficeIMO.Toml.Benchmarks;

/// <summary>
/// The same three operations in each library. Every operation returns a count of what it saw, which setup compares
/// across libraries before anything is timed.
/// </summary>
public static class TomlLibraries {
    // ---- Parse: one pass over the text, materializing keys and string values -------------------------------------

    /// <summary>
    /// OfficeIMO's pull reader; keys and strings are read as strings and every other scalar is decoded, as the reference
    /// parser's events carry them.
    /// </summary>
    public static long ParseOfficeIMO(string toml) {
        var reader = new TomlReader(toml);
        long values = 0;
        while (reader.Read()) {
            switch (reader.TokenType) {
                case TomlTokenType.Key:
                    _ = reader.GetString();
                    break;
                case TomlTokenType.String:
                    _ = reader.GetString();
                    values++;
                    break;
                case TomlTokenType.Integer:
                    _ = reader.GetInt64();
                    values++;
                    break;
                case TomlTokenType.Float:
                    _ = reader.GetDouble();
                    values++;
                    break;
                case TomlTokenType.Boolean:
                    _ = reader.GetBoolean();
                    values++;
                    break;
                case TomlTokenType.OffsetDateTime:
                case TomlTokenType.LocalDateTime:
                case TomlTokenType.LocalDate:
                case TomlTokenType.LocalTime:
                    _ = reader.GetDateTime();
                    values++;
                    break;
            }
        }
        return values;
    }

    /// <summary>Tomlyn's incremental event parser, reading every key and value its events carry.</summary>
    public static long ParseTomlyn(string toml) {
        var parser = Tomlyn.Parsing.TomlParser.Create(toml);
        long values = 0;
        while (parser.MoveNext()) {
            switch (parser.Current.Kind) {
                case Tomlyn.Parsing.TomlParseEventKind.PropertyName:
                    _ = parser.GetPropertyName();
                    break;
                case Tomlyn.Parsing.TomlParseEventKind.String:
                    _ = parser.GetString();
                    values++;
                    break;
                case Tomlyn.Parsing.TomlParseEventKind.Integer:
                    _ = parser.Current.GetInt64();
                    values++;
                    break;
                case Tomlyn.Parsing.TomlParseEventKind.Float:
                    _ = parser.Current.GetDouble();
                    values++;
                    break;
                case Tomlyn.Parsing.TomlParseEventKind.Boolean:
                    _ = parser.Current.GetBoolean();
                    values++;
                    break;
                case Tomlyn.Parsing.TomlParseEventKind.DateTime:
                    _ = parser.Current.GetTomlDateTime();
                    values++;
                    break;
            }
        }
        return values;
    }

    /// <summary>
    /// Meziantou.Framework.Toml's forward-only reader over UTF-8 bytes, its native input, reading every key and value.
    /// It checks syntax only; duplicate keys are checked by its document, as Tomlyn's event parser leaves them to its model.
    /// </summary>
    public static long ParseMeziantou(byte[] utf8) {
        var reader = new Mz.Utf8TomlReader(utf8);
        long values = 0;
        while (reader.Read()) {
            switch (reader.TokenType) {
                case Mz.Utf8TomlTokenType.PropertyName:
                    _ = reader.GetString();
                    break;
                case Mz.Utf8TomlTokenType.String:
                    _ = reader.GetString();
                    values++;
                    break;
                case Mz.Utf8TomlTokenType.Integer:
                    _ = reader.GetInt64();
                    values++;
                    break;
                case Mz.Utf8TomlTokenType.Float:
                    _ = reader.GetDouble();
                    values++;
                    break;
                case Mz.Utf8TomlTokenType.Boolean:
                    _ = reader.GetBoolean();
                    values++;
                    break;
                case Mz.Utf8TomlTokenType.OffsetDateTime:
                case Mz.Utf8TomlTokenType.LocalDateTime:
                case Mz.Utf8TomlTokenType.LocalDate:
                case Mz.Utf8TomlTokenType.LocalTime:
                    _ = reader.GetTomlDateTime();
                    values++;
                    break;
            }
        }
        return values;
    }

    // ---- Load: the library's document model ----------------------------------------------------------------------

    public static TomlDocument LoadOfficeIMO(string toml) => TomlDocument.Parse(toml);

    public static Tomlyn.Model.TomlTable LoadTomlyn(string toml) => Tomlyn.TomlSerializer.Deserialize<Tomlyn.Model.TomlTable>(toml)!;

    public static Tomlet.Models.TomlDocument LoadTomlet(string toml) => new Tomlet.TomlParser().Parse(toml);

    /// <summary>CsToml reads UTF-8 bytes, its native input, into its <c>TomlDocument</c>.</summary>
    public static CsToml.TomlDocument LoadCsToml(byte[] utf8) => CsToml.CsTomlSerializer.Deserialize<CsToml.TomlDocument>(utf8);

    /// <summary>Meziantou.Framework.Toml's read-only document over UTF-8 bytes. Dispose it after use: its buffers are pooled.</summary>
    public static Mz.TomlDocument LoadMeziantou(byte[] utf8) => Mz.TomlDocument.Parse(utf8);

    /// <summary>Counts leaf values and decodes each one, which this document leaves until a value is asked for.</summary>
    public static long CountMeziantou(Mz.TomlElement element) {
        switch (element.ValueKind) {
            case Mz.TomlValueKind.Table: {
                long count = 0;
                foreach (var property in element.EnumerateTable()) {
                    _ = property.Name;
                    count += CountMeziantou(property.Value);
                }
                return count;
            }
            case Mz.TomlValueKind.Array: {
                long count = 0;
                foreach (Mz.TomlElement item in element.EnumerateArray()) count += CountMeziantou(item);
                return count;
            }
            case Mz.TomlValueKind.String:
                _ = element.GetString();
                return 1;
            case Mz.TomlValueKind.Integer:
                _ = element.GetInt64();
                return 1;
            case Mz.TomlValueKind.Float:
                _ = element.GetDouble();
                return 1;
            case Mz.TomlValueKind.Boolean:
                _ = element.GetBoolean();
                return 1;
            default:
                _ = element.GetTomlDateTime();
                return 1;
        }
    }

    /// <summary>Counts leaf values; OfficeIMO decodes each one, which the reference loaders do while loading.</summary>
    public static long CountOfficeIMO(TomlNode node) {
        switch (node) {
            case TomlTable table: {
                long count = 0;
                foreach (KeyValuePair<string, TomlNode> entry in table) count += CountOfficeIMO(entry.Value);
                return count;
            }
            case TomlTableArray tables: {
                long count = 0;
                foreach (TomlTable table in tables) count += CountOfficeIMO(table);
                return count;
            }
            case TomlArray array: {
                long count = 0;
                foreach (TomlNode item in array) count += CountOfficeIMO(item);
                return count;
            }
            default:
                _ = ((TomlValue)node).Value;
                return 1;
        }
    }

    public static long CountTomlyn(object? value) => value switch {
        Tomlyn.Model.TomlTable table => table.Sum(entry => CountTomlyn(entry.Value)),
        Tomlyn.Model.TomlTableArray tables => tables.Sum(t => CountTomlyn(t)),
        Tomlyn.Model.TomlArray array => array.Sum(CountTomlyn),
        _ => 1
    };

    public static long CountTomlet(Tomlet.Models.TomlValue value) => value switch {
        Tomlet.Models.TomlTable table => table.Entries.Values.Sum(CountTomlet),
        Tomlet.Models.TomlArray array => array.ArrayValues.Sum(CountTomlet),
        _ => 1
    };

    /// <summary>Counts the leaf values of a CsToml document through its own dictionary projection.</summary>
    public static long CountCsToml(CsToml.TomlDocument document) => CountCsTomlValue(document.ToDictionary<object, object>());

    private static long CountCsTomlValue(object? value) => value switch {
        System.Collections.IDictionary table => table.Values.Cast<object?>().Sum(CountCsTomlValue),
        string => 1,
        System.Collections.IEnumerable array => array.Cast<object?>().Sum(CountCsTomlValue),
        _ => 1
    };

    // ---- Unchanged load and save ---------------------------------------------------------------------------------

    public static string SaveOfficeIMO(string toml) => TomlDocument.Parse(toml).ToString();

    /// <summary>Tomlyn's full-fidelity syntax tree, which also reproduces its source.</summary>
    public static string SaveTomlyn(string toml) => Tomlyn.Parsing.SyntaxParser.Parse(toml, null, true).ToString();
}
