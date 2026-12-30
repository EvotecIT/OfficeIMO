using System.Collections.ObjectModel;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Json;

/// <summary>The kind of a <see cref="JsonData"/> value.</summary>
public enum JsonDataKind : byte {
    /// <summary>The JSON <c>null</c> value.</summary>
    Null = 0,
    /// <summary><c>true</c> or <c>false</c>.</summary>
    Boolean,
    /// <summary>A number, integer or not.</summary>
    Number,
    /// <summary>A string.</summary>
    String,
    /// <summary>An ordered list of values.</summary>
    Array,
    /// <summary>A set of named values in source order.</summary>
    Object
}

/// <summary>
/// An immutable value in the JSON data model: what a JSON, YAML or TOML document means, independent of its syntax. Each
/// value can carry the one-based line and column it came from and the source node, so findings about it point back
/// into the original file. <see cref="JsonSchema"/> validates it; the YAML and TOML document models convert to it.
/// </summary>
/// <remarks>
/// Numbers keep their exact decimal value at any precision, so <c>0.1</c>, <c>multipleOf</c> and numbers beyond
/// <see cref="decimal"/> or <see cref="double"/> range compare exactly; only infinities and NaN are inexact. Objects
/// keep their properties in source order; a repeated name keeps its first position and its last value. Values nest at
/// most 1024 levels deep.
/// </remarks>
public sealed class JsonData {
    internal const int LinearLookupLimit = 8;
    /// <summary>The deepest nesting a value may have, so comparing, hashing and writing it never exhaust the stack.</summary>
    internal const int MaxNesting = 1024;

    // Bounds of a small number: a whole number of up to 18 digits, or up to 15 digits with up to 22 decimal places,
    // whose double is one correctly rounded division.
    private const long SmallIntegerLimit = 1_000_000_000_000_000_000, SmallFractionLimit = 1_000_000_000_000_000;
    private const int MaxSmallScale = 22;
    private static readonly double[] PowersOfTen = {
        1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19, 1e20, 1e21, 1e22
    };

    private enum NumberForm : byte {
        /// <summary>_bits holds a double: infinity or NaN.</summary>
        Inexact = 0,
        /// <summary>_bits × 10^-_small, without trailing zeros in the fraction. Every value that fits uses this form.</summary>
        Small,
        /// <summary>_data holds the boxed exact number and _bits its double.</summary>
        Exact
    }

    // Documents hold one of these for every value, so the fields are shared between kinds to keep it small.
    /// <summary>
    /// The text of a string, the values of an array or object, or a number in its exact form. Text and exact numbers
    /// with a source node are inside a <see cref="JsonDataSourced"/>, and arrays and objects with one inside their view;
    /// for the other values, which need no object, this is the source node. An array or object read from text gets its
    /// view when a caller first asks for it, which replaces the plain array here.
    /// </summary>
    private object? _data;
    /// <summary>A number as its form says, or 1 for true.</summary>
    private readonly long _bits;
    /// <summary>The decimal places of a small number, or the nesting height of an array or object.</summary>
    private readonly short _small;
    private readonly NumberForm _form;

    private JsonData(JsonDataKind kind, object? data, long bits, int small, NumberForm form, JsonDataLocation location) {
        Kind = kind;
        _data = data;
        _bits = bits;
        _small = (short)small;
        _form = form;
        Line = location.Line;
        Column = location.Column;
        if (location.Source is object source) {
            _data = data switch {
                null => source,
                JsonData[] items => new JsonDataItems(items, source),
                KeyValuePair<string, JsonData>[] properties => new JsonDataProperties(properties, source),
                _ => new JsonDataSourced(data, source)
            };
        }
    }

    /// <summary>Creates an array that takes ownership of <paramref name="items"/>, none of which is null.</summary>
    internal static JsonData FromItems(JsonData[] items, JsonDataLocation location) {
        int height = 0;
        foreach (JsonData item in items) height = Math.Max(height, item.Height);
        return new JsonData(JsonDataKind.Array, items, 0, CheckHeight(height + 1), default, location);
    }

    /// <summary>Creates an object that takes ownership of <paramref name="properties"/>, whose names are unique.</summary>
    internal static JsonData FromProperties(KeyValuePair<string, JsonData>[] properties, JsonDataLocation location) {
        int height = 0;
        foreach (KeyValuePair<string, JsonData> property in properties) height = Math.Max(height, property.Value.Height);
        return new JsonData(JsonDataKind.Object, properties.Length > LinearLookupLimit && location.Source is null ? new JsonDataProperties(properties, null) : properties, 0, CheckHeight(height + 1), default, location);
    }

    /// <summary>
    /// Merges repeated names in place, keeping the first position and the last value, and returns the new count.
    /// <paramref name="seen"/> is scratch space a caller can pass again.
    /// </summary>
    internal static int MergeRepeatedNames(KeyValuePair<string, JsonData>[] properties, int start, int count, ref Dictionary<string, int>? seen) {
        int kept = 0;
        if (count <= LinearLookupLimit) {
            for (int i = 0; i < count; i++) {
                KeyValuePair<string, JsonData> property = properties[start + i];
                int position = 0;
                while (position < kept && !string.Equals(properties[start + position].Key, property.Key, StringComparison.Ordinal)) position++;
                properties[start + position] = property;
                if (position == kept) kept++;
            }
            return kept;
        }
        seen ??= new Dictionary<string, int>(count, StringComparer.Ordinal);
        for (int i = 0; i < count; i++) {
            KeyValuePair<string, JsonData> property = properties[start + i];
            if (!seen.TryGetValue(property.Key, out int position)) {
                position = kept++;
                seen.Add(property.Key, position);
            }
            properties[start + position] = property;
        }
        return kept;
    }

    internal int Height => Kind is JsonDataKind.Array or JsonDataKind.Object ? _small : 0;
    /// <summary>The items of an array, for reading only.</summary>
    internal JsonData[] ItemArray => _data as JsonData[] ?? ((JsonDataItems)_data!).Array;
    /// <summary>The properties of an object, for reading only.</summary>
    internal KeyValuePair<string, JsonData>[] PropertyArray => _data as KeyValuePair<string, JsonData>[] ?? ((JsonDataProperties)_data!).Array;
    private string Text => _data as string ?? (string)((JsonDataSourced)_data!).Data;
    private JsonExactNumber ExactData => (JsonExactNumber)(_data is JsonDataSourced sourced ? sourced.Data : _data!);

    private static int CheckHeight(int height) => height <= MaxNesting ? height
        : throw new ArgumentException("The value nests deeper than " + MaxNesting.ToString(CultureInfo.InvariantCulture) + " levels.");

    /// <summary>Gets the kind of value.</summary>
    public JsonDataKind Kind { get; }

    /// <summary>Gets the one-based line the value starts on, or 0 when it has no source position.</summary>
    public int Line { get; }

    /// <summary>Gets the one-based column the value starts at, or 0 when it has no source position.</summary>
    public int Column { get; }

    /// <summary>Gets the node the value was converted from, such as a <c>YamlNode</c> or <c>TomlNode</c>, or null.</summary>
    public object? Source => _data switch {
        JsonDataSourced sourced => sourced.Source,
        JsonDataItems items when Kind == JsonDataKind.Array => items.Source,
        JsonDataProperties properties when Kind == JsonDataKind.Object => properties.Source,
        _ => Kind is JsonDataKind.Null or JsonDataKind.Boolean || Kind == JsonDataKind.Number && _form != NumberForm.Exact ? _data : null
    };

    /// <summary>Gets where the value came from.</summary>
    public JsonDataLocation Location => new JsonDataLocation(Line, Column, Source);

    /// <summary>Gets whether the value is a number with no fractional part, such as <c>3</c> or <c>3.0</c>.</summary>
    public bool IsInteger => Kind == JsonDataKind.Number && _form switch {
        NumberForm.Small => _small == 0,
        NumberForm.Exact => ExactData.IsInteger,
        _ => false
    };

    /// <summary>Gets the items of an array, or an empty list for other kinds.</summary>
    public IReadOnlyList<JsonData> Items => Kind == JsonDataKind.Array ? ItemsView() : JsonDataItems.None;

    /// <summary>Gets the properties of an object in source order, or an empty list for other kinds.</summary>
    public IReadOnlyList<KeyValuePair<string, JsonData>> Properties => Kind == JsonDataKind.Object ? PropertiesView() : JsonDataProperties.None;

    // Several threads can ask at once: each reads the field a single time, and views made twice hold the same values.
    private JsonDataItems ItemsView() {
        object data = _data!;
        if (data is JsonDataItems view) return view;
        var items = (JsonData[])data;
        view = items.Length == 0 ? JsonDataItems.None : new JsonDataItems(items, null);
        _data = view;
        return view;
    }

    private JsonDataProperties PropertiesView() {
        object data = _data!;
        if (data is JsonDataProperties view) return view;
        var properties = (KeyValuePair<string, JsonData>[])data;
        view = properties.Length == 0 ? JsonDataProperties.None : new JsonDataProperties(properties, null);
        _data = view;
        return view;
    }

    /// <summary>Creates the null value.</summary>
    public static JsonData CreateNull(JsonDataLocation location = default) => new JsonData(JsonDataKind.Null, null, 0, 0, default, location);

    /// <summary>Creates a boolean.</summary>
    public static JsonData CreateBoolean(bool value, JsonDataLocation location = default) => new JsonData(JsonDataKind.Boolean, null, value ? 1 : 0, 0, default, location);

    /// <summary>Creates a string.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="value"/> is null.</exception>
    public static JsonData CreateString(string value, JsonDataLocation location = default) =>
        new JsonData(JsonDataKind.String, value ?? throw new ArgumentNullException(nameof(value)), 0, 0, default, location);

    /// <summary>Creates an exact number.</summary>
    public static JsonData CreateNumber(decimal value) => CreateNumber(value, default);

    /// <summary>Creates an exact number with its source location.</summary>
    public static JsonData CreateNumber(decimal value, JsonDataLocation location) {
        JsonExactNumber.TryParse(value.ToString(CultureInfo.InvariantCulture), out JsonExactNumber exact);
        return FromExact(exact, (double)value, location);
    }

    /// <summary>Creates an integer.</summary>
    public static JsonData CreateNumber(long value) => CreateNumber(value, default);

    /// <summary>Creates an integer with its source location.</summary>
    public static JsonData CreateNumber(long value, JsonDataLocation location) =>
        FitsSmall(value, 0) ? FromSmall(value, 0, location) : FromExact(JsonExactNumber.FromInt64(value), value, location);

    /// <summary>
    /// Creates a binary floating-point number. Finite values are kept as the exact decimal of their shortest round-trip
    /// form, so <c>0.1</c> stays 0.1; infinities and NaN, which JSON cannot write, are kept as inexact numbers.
    /// </summary>
    public static JsonData CreateNumber(double value) => CreateNumber(value, default);

    /// <summary>Creates a binary floating-point number with its source location; see <see cref="CreateNumber(double)"/>.</summary>
    public static JsonData CreateNumber(double value, JsonDataLocation location) {
        if (double.IsNaN(value) || double.IsInfinity(value)) return FromInexact(value, location);
        if (value != 0 && Math.Abs(value) < SmallFractionLimit && Math.Floor(value) == value) return FromSmall((long)value, 0, location);
        JsonExactNumber.TryParse(Internal.OfficeRoundTripNumberText.Format(value, CultureInfo.InvariantCulture), out JsonExactNumber exact);
        return FromExact(exact, value, location);
    }

    /// <summary>Creates the number <paramref name="digits"/> × 10^-<paramref name="scale"/> without going through text; returns false when it is not small.</summary>
    internal static bool TryCreateSmallNumber(long digits, int scale, JsonDataLocation location, out JsonData? number) {
        while (scale > 0 && digits % 10 == 0) {
            digits /= 10;
            scale--;
        }
        number = FitsSmall(digits, scale) ? FromSmall(digits, scale, location) : null;
        return number is not null;
    }

    private static bool FitsSmall(long digits, int scale) {
        long limit = scale == 0 ? SmallIntegerLimit : SmallFractionLimit;
        return digits < limit && digits > -limit && scale <= MaxSmallScale;
    }

    private static JsonData FromSmall(long digits, int scale, JsonDataLocation location) => new JsonData(JsonDataKind.Number, null, digits, scale, NumberForm.Small, location);

    private static JsonData FromInexact(double value, JsonDataLocation location) =>
        new JsonData(JsonDataKind.Number, null, BitConverter.DoubleToInt64Bits(value), 0, NumberForm.Inexact, location);

    /// <summary>Creates a number from its exact value, in the small form when it fits; negative zero keeps its double's sign.</summary>
    private static JsonData FromExact(JsonExactNumber exact, double value, JsonDataLocation location) {
        long bits = BitConverter.DoubleToInt64Bits(value);
        int scale = Math.Max(0, -exact.Exponent);
        bool fits = exact.Exponent >= 0 ? (long)exact.Digits + exact.Exponent <= 18 : exact.Digits <= 15 && scale <= MaxSmallScale;
        if (!fits || (exact.Sign == 0 && bits < 0)) return new JsonData(JsonDataKind.Number, exact, bits, 0, NumberForm.Exact, location);
        long digits = 0;
        foreach (char c in exact.ToString()) {
            if (c == 'e') break;
            if (c >= '0' && c <= '9') digits = digits * 10 + (c - '0');
        }
        return FromSmall(exact.Sign < 0 ? -digits : digits, scale, location);
    }

    /// <summary>Creates a number from number text such as <c>-1.5e3</c>, keeping its exact value at any precision.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="text"/> is null.</exception>
    /// <exception cref="FormatException"><paramref name="text"/> is not a number.</exception>
    public static JsonData ParseNumber(string text, JsonDataLocation location = default) {
        if (text is null) throw new ArgumentNullException(nameof(text));
        if (!TryParseNumber(text, out double value, out JsonExactNumber exact, out bool hasExact)) {
            throw new FormatException("'" + text + "' is not a number, or its exponent is outside the supported range of nine significant digits.");
        }
        return hasExact ? FromExact(exact, value, location) : FromInexact(value, location);
    }

    /// <summary>Creates an array from its items.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="items"/> or one of its items is null.</exception>
    /// <exception cref="ArgumentException">The value would nest deeper than 1024 levels.</exception>
    public static JsonData CreateArray(IEnumerable<JsonData> items, JsonDataLocation location = default) {
        if (items is null) throw new ArgumentNullException(nameof(items));
        JsonData[] array = items.ToArray();
        foreach (JsonData item in array) {
            if (item is null) throw new ArgumentNullException(nameof(items), "Array items cannot be null; use JsonData.CreateNull.");
        }
        return FromItems(array, location);
    }

    /// <summary>Creates an object from its properties. A repeated name keeps its first position and its last value.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="properties"/>, a name or a value is null.</exception>
    /// <exception cref="ArgumentException">The value would nest deeper than 1024 levels.</exception>
    public static JsonData CreateObject(IEnumerable<KeyValuePair<string, JsonData>> properties, JsonDataLocation location = default) {
        if (properties is null) throw new ArgumentNullException(nameof(properties));
        KeyValuePair<string, JsonData>[] array = properties.ToArray();
        foreach (KeyValuePair<string, JsonData> property in array) {
            if (property.Key is null) throw new ArgumentNullException(nameof(properties), "Property names cannot be null.");
            if (property.Value is null) throw new ArgumentNullException(nameof(properties), "Property values cannot be null; use JsonData.CreateNull.");
        }
        Dictionary<string, int>? seen = null;
        int count = MergeRepeatedNames(array, 0, array.Length, ref seen);
        if (count != array.Length) Array.Resize(ref array, count);
        return FromProperties(array, location);
    }

    /// <summary>Parses JSON text (RFC 8259), recording the line and column of every value.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="json"/> is null.</exception>
    /// <exception cref="FormatException">The text is not JSON, or nests deeper than 512 levels.</exception>
    public static JsonData Parse(string json) {
        if (json is null) throw new ArgumentNullException(nameof(json));
        return new JsonDataParser(json).ParseDocument();
    }

    /// <summary>Parses JSON text in the given syntax, recording the line and column of every value. Comments are dropped.</summary>
    /// <remarks>
    /// JSON5 <c>Infinity</c> and <c>NaN</c> are refused, because JSON has no value for them, and so are hexadecimal numbers
    /// with more than 1,024 digits.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="json"/> is null.</exception>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="syntax"/> is not a known syntax.</exception>
    /// <exception cref="FormatException">The text does not follow the syntax, or nests deeper than 512 levels.</exception>
    public static JsonData Parse(string json, JsonSyntax syntax) {
        if (json is null) throw new ArgumentNullException(nameof(json));
        if (syntax is not (JsonSyntax.Strict or JsonSyntax.Comments or JsonSyntax.Json5)) {
            throw new ArgumentOutOfRangeException(nameof(syntax), syntax, "Unknown JSON syntax.");
        }
        return new JsonDataParser(json, syntax: syntax).ParseDocument();
    }

    internal static JsonData ParseWithUniquePropertyNames(string json) {
        if (json is null) throw new ArgumentNullException(nameof(json));
        return new JsonDataParser(json, rejectDuplicateNames: true).ParseDocument();
    }

    /// <summary>Gets a boolean's value.</summary>
    /// <exception cref="InvalidOperationException">The value is not a boolean.</exception>
    public bool GetBoolean() => Kind == JsonDataKind.Boolean ? _bits != 0 : throw WrongKind(JsonDataKind.Boolean);

    /// <summary>Gets a string's value.</summary>
    /// <exception cref="InvalidOperationException">The value is not a string.</exception>
    public string GetString() => Kind == JsonDataKind.String ? Text : throw WrongKind(JsonDataKind.String);

    /// <summary>Gets a number as a <see cref="double"/>.</summary>
    /// <exception cref="InvalidOperationException">The value is not a number.</exception>
    public double GetDouble() => Kind == JsonDataKind.Number ? DoubleValue : throw WrongKind(JsonDataKind.Number);

    /// <summary>Gets a number as an exact <see cref="decimal"/>; returns false for non-numbers and numbers a decimal cannot hold exactly.</summary>
    public bool TryGetDecimal(out decimal value) {
        value = 0;
        if (Kind != JsonDataKind.Number || _form == NumberForm.Inexact) return false;
        if (_form == NumberForm.Exact) return ExactData.TryToDecimal(out value);
        value = SmallToDecimal();
        return true;
    }

    /// <summary>Gets an object's property by name.</summary>
    public bool TryGetProperty(string name, out JsonData value) {
        if (name is null) throw new ArgumentNullException(nameof(name));
        value = null!;
        if (Kind != JsonDataKind.Object) return false;
        KeyValuePair<string, JsonData>[] properties = PropertyArray;
        int index = IndexOf(properties, name);
        if (index < 0) return false;
        value = properties[index].Value;
        return true;
    }

    /// <summary>Writes the value as compact JSON. Infinite and NaN numbers, which JSON cannot hold, are written as strings.</summary>
    public override string ToString() {
        using var text = new JsonTextBuilder(int.MaxValue);
        Write(text, this);
        return text.ToString();
    }

    /// <summary>Writes compact JSON with the number text that <see cref="JsonDataParser.KeepNumberText"/> kept, so 1.50 stays 1.50.</summary>
    internal string ToStringWithNumberText() {
        using var text = new JsonTextBuilder(int.MaxValue);
        Write(text, this, numberText: true);
        return text.ToString();
    }

    /// <summary>Writes the value as compact JSON, cut to <paramref name="limit"/> characters with an ellipsis, without writing the rest.</summary>
    internal string ToString(int limit) {
        using var text = new JsonTextBuilder(limit);
        return Write(text, this) ? text.ToString() : text.ToString().Substring(0, limit - 3) + "...";
    }

    /// <summary>Returns whether two values are equal in the JSON data model: numbers by value, objects regardless of property order.</summary>
    public static bool DeepEquals(JsonData? left, JsonData? right) => DeepEquals(left, right, null, null);

    /// <summary>As <see cref="DeepEquals(JsonData?, JsonData?)"/>, reporting its work to <paramref name="charge"/>, which can stop it by throwing.</summary>
    internal static bool DeepEquals(JsonData? left, JsonData? right, Action<long> charge) => DeepEquals(left, right, null, charge);

    /// <summary>The steps a comparison of two scalars counts for: long strings and numbers count by length.</summary>
    internal static long CompareCost(JsonData left, JsonData right) => 1 + Math.Min(left.TextLength, right.TextLength) / 64;

    private int TextLength => Kind == JsonDataKind.String ? Text.Length : _form == NumberForm.Exact ? ExactData.Digits : 0;

    // Values can share subtrees, as YAML aliases do; remembering container pairs already found equal keeps the
    // comparison linear in the number of distinct nodes.
    private static bool DeepEquals(JsonData? left, JsonData? right, HashSet<KeyValuePair<JsonData, JsonData>>? equal, Action<long>? charge) {
        if (ReferenceEquals(left, right)) {
            charge?.Invoke(1);
            return true;
        }
        if (left is null || right is null || left.Kind != right.Kind) return false;
        charge?.Invoke(CompareCost(left, right));
        if (left.Kind is JsonDataKind.Array or JsonDataKind.Object) {
            equal ??= new HashSet<KeyValuePair<JsonData, JsonData>>(PairComparer.Instance);
            if (equal.Contains(new KeyValuePair<JsonData, JsonData>(left, right))) return true;
            if (!ContainersEqual(left, right, equal, charge)) return false;
            equal.Add(new KeyValuePair<JsonData, JsonData>(left, right));
            return true;
        }
        switch (left.Kind) {
            case JsonDataKind.Null: return true;
            case JsonDataKind.Boolean: return left._bits == right._bits;
            case JsonDataKind.String: return string.Equals(left.Text, right.Text, StringComparison.Ordinal);
            default: return CompareNumbers(left, right) == 0;
        }
    }

    private static bool ContainersEqual(JsonData left, JsonData right, HashSet<KeyValuePair<JsonData, JsonData>> equal, Action<long>? charge) {
        if (left.Kind == JsonDataKind.Array) {
            JsonData[] leftItems = left.ItemArray, rightItems = right.ItemArray;
            if (leftItems.Length != rightItems.Length) return false;
            for (int i = 0; i < leftItems.Length; i++) {
                if (!DeepEquals(leftItems[i], rightItems[i], equal, charge)) return false;
            }
            return true;
        }
        if (left.PropertyArray.Length != right.PropertyArray.Length) return false;
        foreach (KeyValuePair<string, JsonData> property in left.PropertyArray) {
            // Finding the name reads all of it.
            if (property.Key.Length >= 64) charge?.Invoke(property.Key.Length / 64);
            if (!right.TryGetProperty(property.Key, out JsonData other) || !DeepEquals(property.Value, other, equal, charge)) return false;
        }
        return true;
    }

    /// <summary>
    /// A hash consistent with <see cref="DeepEquals(JsonData?, JsonData?)"/>. Pass the same <paramref name="hashes"/>
    /// for several values so shared subtrees are hashed once.
    /// </summary>
    internal static int DeepHash(JsonData value, Dictionary<JsonData, int> hashes) {
        if (value.Kind is not (JsonDataKind.Array or JsonDataKind.Object)) return ShallowHash(value);
        if (hashes.TryGetValue(value, out int known)) return known;
        int hash;
        unchecked {
            if (value.Kind == JsonDataKind.Array) {
                hash = 17;
                foreach (JsonData item in value.ItemArray) hash = hash * 31 + DeepHash(item, hashes);
            } else {
                hash = 19;
                // Order-independent combination, as property order does not matter.
                foreach (KeyValuePair<string, JsonData> property in value.PropertyArray) hash += StringComparer.Ordinal.GetHashCode(property.Key) ^ DeepHash(property.Value, hashes) * 7;
            }
        }
        hashes[value] = hash;
        return hash;
    }

    private static int ShallowHash(JsonData value) {
        unchecked {
            switch (value.Kind) {
                case JsonDataKind.Null: return 1;
                case JsonDataKind.Boolean: return value._bits != 0 ? 3 : 2;
                case JsonDataKind.String: return StringComparer.Ordinal.GetHashCode(value.Text);
                default:
                    // Both exact forms are normalized and a value has only one of them, except that negative zero equals zero.
                    if (value._form == NumberForm.Small) return value._bits.GetHashCode() ^ value._small * 397;
                    if (value._form == NumberForm.Inexact) return value.DoubleValue.GetHashCode();
                    var exact = value.ExactData;
                    return exact.Sign == 0 ? 0L.GetHashCode() : exact.GetHashCode();
            }
        }
    }

    /// <summary>Compares two numbers exactly when both are finite, otherwise as doubles.</summary>
    internal static int CompareNumbers(JsonData left, JsonData right) {
        if (left._form == NumberForm.Small && right._form == NumberForm.Small) {
            return left._small == right._small ? left._bits.CompareTo(right._bits) : decimal.Compare(left.SmallToDecimal(), right.SmallToDecimal());
        }
        if (left.HasExact && right.HasExact) return JsonExactNumber.Compare(left.Exact, right.Exact);
        if (left.HasExact != right.HasExact) {
            // A finite number is below positive infinity and above negative infinity and NaN, even when its double
            // approximation overflows.
            double other = left.HasExact ? right.DoubleValue : left.DoubleValue;
            int exactVersusOther = double.IsPositiveInfinity(other) ? -1 : 1;
            return left.HasExact ? exactVersusOther : -exactVersusOther;
        }
        return left.DoubleValue.CompareTo(right.DoubleValue);
    }

    internal bool HasExact => _form != NumberForm.Inexact;

    /// <summary>The exact value; a small number builds it on each call.</summary>
    internal JsonExactNumber Exact {
        get {
            if (_form == NumberForm.Exact) return ExactData;
            if (_small == 0) return JsonExactNumber.FromInt64(_bits);
            JsonExactNumber.TryParse(_bits.ToString(CultureInfo.InvariantCulture) + "e-" + _small.ToString(CultureInfo.InvariantCulture), out JsonExactNumber number);
            return number;
        }
    }

    internal double DoubleValue => _form == NumberForm.Small ? _bits / PowersOfTen[_small] : BitConverter.Int64BitsToDouble(_bits);

    /// <summary>Gets a whole number of up to 18 digits.</summary>
    internal bool TryGetSmallInteger(out long value) {
        value = _bits;
        return _form == NumberForm.Small && _small == 0;
    }

    private decimal SmallToDecimal() {
        ulong digits = (ulong)Math.Abs(_bits);
        return new decimal(unchecked((int)digits), unchecked((int)(digits >> 32)), 0, _bits < 0, (byte)_small);
    }

    internal int IndexOf(string name) => Kind == JsonDataKind.Object ? IndexOf(PropertyArray, name) : -1;

    private int IndexOf(KeyValuePair<string, JsonData>[] properties, string name) {
        // Larger objects always have their view, which keeps an index.
        if (properties.Length > LinearLookupLimit) return ((JsonDataProperties)_data!).IndexOf(name);
        for (int i = 0; i < properties.Length; i++) {
            if (string.Equals(properties[i].Key, name, StringComparison.Ordinal)) return i;
        }
        return -1;
    }

    internal static bool TryParseNumber(string text, out double value, out JsonExactNumber exact, out bool hasExact) {
        hasExact = JsonExactNumber.TryParse(text, out exact);
        bool parsed = Internal.OfficeRoundTripNumberText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
        if (hasExact) {
            // .NET Framework reports overflow instead of returning infinity.
            if (!parsed) value = exact.Sign < 0 ? double.NegativeInfinity : double.PositiveInfinity;
            return true;
        }
        // Number text the exact parser rejects has an exponent beyond its range; a double would silently turn it into
        // infinity or zero. Only the words for infinity and NaN stay inexact.
        if (!parsed || !(double.IsNaN(value) || double.IsInfinity(value))) return false;
        foreach (char c in text) {
            if (c >= '0' && c <= '9') return false;
        }
        return true;
    }

    private InvalidOperationException WrongKind(JsonDataKind expected) =>
        new InvalidOperationException("The value is " + Describe(Kind) + ", not " + Describe(expected) + ".");

    internal static string Describe(JsonDataKind kind) => kind switch {
        JsonDataKind.Null => "null",
        JsonDataKind.Boolean => "a boolean",
        JsonDataKind.Number => "a number",
        JsonDataKind.String => "a string",
        JsonDataKind.Array => "an array",
        _ => "an object"
    };

    /// <summary>Appends the value as compact JSON; stops and returns false once the text is longer than its limit.</summary>
    private static bool Write(JsonTextBuilder text, JsonData value, bool numberText = false) {
        switch (value.Kind) {
            case JsonDataKind.Null: return text.Append("null");
            case JsonDataKind.Boolean: return text.Append(value._bits != 0 ? "true" : "false");
            case JsonDataKind.String: return text.AppendQuoted(value.Text);
            case JsonDataKind.Number:
                if (numberText && value.Source is string number) return text.Append(number);
                // With more places a number can need an exponent.
                if (value._form == NumberForm.Small && value._small <= 6) return text.AppendNumber(value._bits, value._small);
                return value.HasExact ? text.Append(value.Exact.ToString()) : text.AppendQuoted(value.DoubleValue.ToString(CultureInfo.InvariantCulture));
            case JsonDataKind.Array:
                JsonData[] items = value.ItemArray;
                text.Append('[');
                for (int i = 0; i < items.Length; i++) {
                    if (i > 0) text.Append(',');
                    if (!Write(text, items[i], numberText)) return false;
                }
                return text.Append(']');
            default:
                KeyValuePair<string, JsonData>[] properties = value.PropertyArray;
                text.Append('{');
                for (int i = 0; i < properties.Length; i++) {
                    if (i > 0) text.Append(',');
                    if (!text.AppendQuoted(properties[i].Key)) return false;
                    text.Append(':');
                    if (!Write(text, properties[i].Value, numberText)) return false;
                }
                return text.Append('}');
        }
    }
}

/// <summary>The text or exact number of a value together with its source node.</summary>
internal sealed class JsonDataSourced {
    public readonly object Data, Source;

    public JsonDataSourced(object data, object source) {
        Data = data;
        Source = source;
    }
}

/// <summary>The items of an array. Callers see a read-only view, so they cannot cast it back to the array and change it.</summary>
internal sealed class JsonDataItems : ReadOnlyCollection<JsonData> {
    public static readonly JsonDataItems None = new JsonDataItems(System.Array.Empty<JsonData>(), null);
    public readonly JsonData[] Array;
    public readonly object? Source;

    public JsonDataItems(JsonData[] items, object? source) : base(items) {
        Array = items;
        Source = source;
    }
}

/// <summary>The properties of an object as a read-only view, with an index of their names once a lookup needs one.</summary>
internal sealed class JsonDataProperties : ReadOnlyCollection<KeyValuePair<string, JsonData>> {
    public static readonly JsonDataProperties None = new JsonDataProperties(System.Array.Empty<KeyValuePair<string, JsonData>>(), null);
    public readonly KeyValuePair<string, JsonData>[] Array;
    public readonly object? Source;
    private Dictionary<string, int>? _index;

    public JsonDataProperties(KeyValuePair<string, JsonData>[] properties, object? source) : base(properties) {
        Array = properties;
        Source = source;
    }

    /// <summary>Finds a name in the index.</summary>
    public int IndexOf(string name) {
        KeyValuePair<string, JsonData>[] properties = Array;
        Dictionary<string, int>? index = _index;
        if (index is null) {
            index = new Dictionary<string, int>(properties.Length, StringComparer.Ordinal);
            for (int i = 0; i < properties.Length; i++) index[properties[i].Key] = i;
            _index = index;
        }
        return index.TryGetValue(name, out int found) ? found : -1;
    }
}

/// <summary>Where a <see cref="JsonData"/> value came from: its one-based line and column, and the source node.</summary>
public readonly struct JsonDataLocation {
    /// <summary>Creates a location. Lines and columns below 1 mean "unknown" and are stored as 0.</summary>
    public JsonDataLocation(int line, int column, object? source = null) {
        Line = line < 1 ? 0 : line;
        Column = column < 1 ? 0 : column;
        Source = source;
    }

    /// <summary>Gets the one-based line, or 0 when unknown.</summary>
    public int Line { get; }

    /// <summary>Gets the one-based column, or 0 when unknown.</summary>
    public int Column { get; }

    /// <summary>Gets the source node, such as a <c>YamlNode</c> or <c>TomlNode</c>, or null.</summary>
    public object? Source { get; }
}

/// <summary>Compares pairs of <see cref="JsonData"/> instances by reference.</summary>
internal sealed class PairComparer : IEqualityComparer<KeyValuePair<JsonData, JsonData>> {
    public static readonly PairComparer Instance = new PairComparer();
    public bool Equals(KeyValuePair<JsonData, JsonData> x, KeyValuePair<JsonData, JsonData> y) => ReferenceEquals(x.Key, y.Key) && ReferenceEquals(x.Value, y.Value);
    public int GetHashCode(KeyValuePair<JsonData, JsonData> obj) => unchecked(RuntimeHelpers.GetHashCode(obj.Key) * 397 ^ RuntimeHelpers.GetHashCode(obj.Value));
}

/// <summary>Compares <see cref="JsonData"/> instances by reference, for caches keyed by schema node.</summary>
internal sealed class JsonDataReferenceComparer : IEqualityComparer<JsonData> {
    public static readonly JsonDataReferenceComparer Instance = new JsonDataReferenceComparer();
    public bool Equals(JsonData? x, JsonData? y) => ReferenceEquals(x, y);
    public int GetHashCode(JsonData obj) => RuntimeHelpers.GetHashCode(obj);
}
