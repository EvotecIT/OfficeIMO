using System.Buffers;
using System.Text;
using System.Text.Json;

namespace OfficeIMO.Adf;

/// <summary>Builds the typed ADF model in one forward pass over the JSON text.</summary>
/// <remarks>
/// Attribute and extension values are collected into one JSON array, which becomes the single document behind every
/// <see cref="JsonElement"/> of the model. When a property is repeated, the last value counts, so shape errors are
/// returned to the enclosing object instead of being thrown where they are found.
/// </remarks>
internal sealed class AdfJsonReader {
    private static readonly UTF8Encoding StrictUtf8 = new(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);

    private readonly CancellationToken _cancellationToken;
    // Children, marks and properties of every open object. Each object takes its own entries off the end when it closes.
    private PooledStack<AdfNode> _nodes;
    private PooledStack<AdfMark> _marks;
    private PooledStack<PendingProperty> _properties;
    // Where each collected value belongs, in order. A value that a repeated property replaced belongs nowhere.
    private PooledStack<ValueTarget> _targets;
    private readonly string?[] _names = new string?[64];
    private byte[] _values = Array.Empty<byte>();
    private int _valuesLength;

    private AdfJsonReader(CancellationToken cancellationToken) => _cancellationToken = cancellationToken;

    internal static AdfDocument Parse(string json, int utf8Length, AdfProcessingOptions options) {
        byte[] buffer = ArrayPool<byte>.Shared.Rent(utf8Length);
        var state = new AdfJsonReader(options.CancellationToken);
        try {
            int length = StrictUtf8.GetBytes(json, 0, json.Length, buffer, 0);
            var readerOptions = new JsonReaderOptions { MaxDepth = options.MaxDepth * 3 + 8 };
            return state.Read(new ReadOnlySpan<byte>(buffer, 0, length), readerOptions);
        } catch (EncoderFallbackException exception) {
            throw new ArgumentException("Cannot transcode invalid UTF-16 string to UTF-8 JSON text.", exception);
        } finally {
            ArrayPool<byte>.Shared.Return(buffer);
            if (state._values.Length > 0) ArrayPool<byte>.Shared.Return(state._values);
            state._nodes.Release();
            state._marks.Release();
            state._properties.Release();
            state._targets.Release();
        }
    }

    private AdfDocument Read(ReadOnlySpan<byte> json, JsonReaderOptions readerOptions) {
        AdfDocument document;
        string? error;
        try {
            var reader = new Utf8JsonReader(json, readerOptions);
            reader.Read();
            error = ReadDocument(ref reader, json, out document);
            reader.Read();
        } catch (InvalidOperationException) {
            // A string with an incomplete surrogate escape. Malformed JSON elsewhere in the text is reported first.
            RequireWellFormed(json, readerOptions);
            throw;
        }
        if (error != null) throw new FormatException(error);
        AssignValues(readerOptions);
        return document;
    }

    private static void RequireWellFormed(ReadOnlySpan<byte> json, JsonReaderOptions readerOptions) {
        var reader = new Utf8JsonReader(json, readerOptions);
        while (reader.Read()) { }
    }

    private string? ReadDocument(ref Utf8JsonReader reader, ReadOnlySpan<byte> json, out AdfDocument document) {
        document = new AdfDocument();
        if (reader.TokenType != JsonTokenType.StartObject) {
            reader.Skip();
            return "An ADF document must be a JSON object.";
        }
        bool hasVersion = false;
        string? type = null;
        List<AdfNode>? content = null;
        string? contentError = null;
        var extensions = new PropertyBag(_properties.Count);
        while (reader.Read() && reader.TokenType != JsonTokenType.EndObject) {
            if (reader.ValueTextEquals("version"u8)) {
                reader.Read();
                hasVersion = TryReadInt32(ref reader, out int version);
                document.Version = version;
            } else if (reader.ValueTextEquals("type"u8)) {
                type = ReadTypeName(ref reader);
            } else if (reader.ValueTextEquals("content"u8)) {
                reader.Read();
                contentError = null;
                content = reader.TokenType == JsonTokenType.StartArray ? ReadNodes(ref reader, json, out contentError) : null;
                if (content == null) reader.Skip();
            } else {
                AddProperty(ref extensions, ref reader, json);
            }
        }
        if (!hasVersion) return "$.version must be an integer.";
        if (type == null) return "$.type must be a non-empty string.";
        document.Type = type;
        if (content == null) return "ADF root property 'content' must be an array.";
        if (contentError != null) return "$" + contentError;
        document.SetParsed(content.Count == 0 ? null : content, TakeProperties(ref extensions));
        return null;
    }

    // Reads the array at the reader's position to its end. The error is relative to the array's owner.
    private List<AdfNode> ReadNodes(ref Utf8JsonReader reader, ReadOnlySpan<byte> json, out string? error) {
        int start = _nodes.Count;
        int index = 0;
        error = null;
        while (reader.Read() && reader.TokenType != JsonTokenType.EndArray) {
            string? nodeError = ReadNode(ref reader, json, out AdfNode? node);
            if (nodeError != null) error ??= ".content[" + index + "]" + nodeError;
            else _nodes.Push(node!);
            index++;
        }
        return _nodes.PopTo(start);
    }

    private string? ReadNode(ref Utf8JsonReader reader, ReadOnlySpan<byte> json, out AdfNode? node) {
        _cancellationToken.ThrowIfCancellationRequested();
        node = null;
        if (reader.TokenType != JsonTokenType.StartObject) {
            reader.Skip();
            return " must be an object.";
        }
        string? type = null;
        string? text = null;
        bool invalidText = false;
        bool hasAttributes = false;
        bool invalidAttributes = false;
        AdfJsonProperties? attributes = null;
        List<AdfNode>? content = null;
        string? contentError = null;
        List<AdfMark>? marks = null;
        string? marksError = null;
        var extensions = new PropertyBag(_properties.Count);
        while (reader.Read() && reader.TokenType != JsonTokenType.EndObject) {
            if (reader.ValueTextEquals("type"u8)) {
                type = ReadTypeName(ref reader);
            } else if (reader.ValueTextEquals("text"u8)) {
                reader.Read();
                invalidText = reader.TokenType != JsonTokenType.String;
                if (invalidText) reader.Skip();
                else text = reader.GetString();
            } else if (reader.ValueTextEquals("content"u8)) {
                reader.Read();
                if (reader.TokenType == JsonTokenType.StartArray) {
                    content = ReadNodes(ref reader, json, out contentError);
                } else {
                    reader.Skip();
                    contentError = ".content must be an array.";
                }
            } else if (reader.ValueTextEquals("marks"u8)) {
                reader.Read();
                if (reader.TokenType == JsonTokenType.StartArray) {
                    marks = ReadMarks(ref reader, json, out marksError);
                } else {
                    reader.Skip();
                    marksError = ".marks must be an array.";
                }
            } else if (reader.ValueTextEquals("attrs"u8)) {
                hasAttributes = true;
                invalidAttributes = !TryReadAttributes(ref reader, json, out attributes);
            } else {
                AddProperty(ref extensions, ref reader, json);
            }
        }
        AdfJsonProperties? extensionData = TakeProperties(ref extensions);
        if (type == null) return ".type must be a non-empty string.";
        if (invalidText) return ".text must be a string.";
        if (invalidAttributes) return ".attrs must be an object.";
        if (contentError != null) return contentError;
        if (marksError != null) return marksError;
        node = new AdfNode(type) {
            Text = text,
            IncludeEmptyAttributes = hasAttributes,
            IncludeEmptyContent = content != null,
            IncludeEmptyMarks = marks != null
        };
        node.SetParsed(content?.Count > 0 ? content : null, marks?.Count > 0 ? marks : null, attributes, extensionData);
        return null;
    }

    private List<AdfMark> ReadMarks(ref Utf8JsonReader reader, ReadOnlySpan<byte> json, out string? error) {
        int start = _marks.Count;
        int index = 0;
        error = null;
        while (reader.Read() && reader.TokenType != JsonTokenType.EndArray) {
            _cancellationToken.ThrowIfCancellationRequested();
            string? markError = ReadMark(ref reader, json, out AdfMark? mark);
            if (markError != null) error ??= ".marks[" + index + "]" + markError;
            else _marks.Push(mark!);
            index++;
        }
        return _marks.PopTo(start);
    }

    private string? ReadMark(ref Utf8JsonReader reader, ReadOnlySpan<byte> json, out AdfMark? mark) {
        mark = null;
        if (reader.TokenType != JsonTokenType.StartObject) {
            reader.Skip();
            return " must be an object.";
        }
        string? type = null;
        bool hasAttributes = false;
        bool invalidAttributes = false;
        AdfJsonProperties? attributes = null;
        var extensions = new PropertyBag(_properties.Count);
        while (reader.Read() && reader.TokenType != JsonTokenType.EndObject) {
            if (reader.ValueTextEquals("type"u8)) {
                type = ReadTypeName(ref reader);
            } else if (reader.ValueTextEquals("attrs"u8)) {
                hasAttributes = true;
                invalidAttributes = !TryReadAttributes(ref reader, json, out attributes);
            } else {
                AddProperty(ref extensions, ref reader, json);
            }
        }
        AdfJsonProperties? extensionData = TakeProperties(ref extensions);
        if (type == null) return ".type must be a non-empty string.";
        if (invalidAttributes) return ".attrs must be an object.";
        mark = new AdfMark(type) { IncludeEmptyAttributes = hasAttributes };
        mark.SetParsed(attributes, extensionData);
        return null;
    }

    private bool TryReadAttributes(ref Utf8JsonReader reader, ReadOnlySpan<byte> json, out AdfJsonProperties? attributes) {
        reader.Read();
        attributes = null;
        if (reader.TokenType != JsonTokenType.StartObject) {
            reader.Skip();
            return false;
        }
        var bag = new PropertyBag(_properties.Count);
        while (reader.Read() && reader.TokenType != JsonTokenType.EndObject) AddProperty(ref bag, ref reader, json);
        attributes = TakeProperties(ref bag);
        return true;
    }

    // Null when the value is not a string with visible text.
    private string? ReadTypeName(ref Utf8JsonReader reader) {
        reader.Read();
        if (reader.TokenType != JsonTokenType.String) {
            reader.Skip();
            return null;
        }
        string type = ReadName(ref reader);
        return string.IsNullOrWhiteSpace(type) ? null : type;
    }

    private static bool TryReadInt32(ref Utf8JsonReader reader, out int value) {
        value = 0;
        if (reader.TokenType != JsonTokenType.Number) {
            reader.Skip();
            return false;
        }
        return reader.TryGetInt32(out value)
            || (reader.TryGetDecimal(out decimal number) && AdfJsonValue.TryConvertInt32(number, out value));
    }

    // Node types and property names repeat throughout a document, so equal ones share a string.
    private string ReadName(ref Utf8JsonReader reader) {
        ReadOnlySpan<byte> utf8 = reader.ValueSpan;
        if (reader.ValueIsEscaped || utf8.Length == 0 || utf8.Length > 32) return reader.GetString()!;
        ref string? slot = ref _names[(utf8.Length * 31 + utf8[0] * 7 + utf8[utf8.Length - 1]) & (_names.Length - 1)];
        if (slot == null || !reader.ValueTextEquals(slot)) slot = reader.GetString()!;
        return slot;
    }

    private void AddProperty(ref PropertyBag bag, ref Utf8JsonReader reader, ReadOnlySpan<byte> json) {
        string name = ReadName(ref reader);
        reader.Read();
        int start = checked((int)reader.TokenStartIndex);
        reader.Skip();
        var property = new PendingProperty(name, _targets.Count);
        AppendValue(json.Slice(start, checked((int)reader.BytesConsumed) - start));
        _targets.Push(default);

        int existing = bag.Find(_properties.Items, name);
        if (existing >= 0) {
            _properties.Items[bag.Start + existing] = property;
        } else {
            _properties.Push(property);
            bag.Added(_properties.Items);
        }
    }

    private AdfJsonProperties? TakeProperties(ref PropertyBag bag) {
        int count = _properties.Count - bag.Start;
        if (count == 0) return null;
        var items = new KeyValuePair<string, JsonElement>[count];
        for (int i = 0; i < count; i++) {
            PendingProperty property = _properties.Items[bag.Start + i];
            items[i] = new KeyValuePair<string, JsonElement>(property.Name, default);
            _targets.Items[property.ValueIndex] = new ValueTarget(items, i);
        }
        _properties.Drop(count);
        return new AdfJsonProperties(items, bag.Positions);
    }

    private void AppendValue(ReadOnlySpan<byte> value) {
        int required = checked(_valuesLength + value.Length + 2);
        if (required > _values.Length) {
            byte[] larger = ArrayPool<byte>.Shared.Rent(Math.Max(required, Math.Max(1024, _values.Length * 2)));
            _values.AsSpan(0, _valuesLength).CopyTo(larger);
            if (_values.Length > 0) ArrayPool<byte>.Shared.Return(_values);
            _values = larger;
        }
        _values[_valuesLength++] = _valuesLength == 1 ? (byte)'[' : (byte)',';
        value.CopyTo(_values.AsSpan(_valuesLength));
        _valuesLength += value.Length;
    }

    private void AssignValues(JsonReaderOptions readerOptions) {
        if (_valuesLength == 0) return;
        _values[_valuesLength++] = (byte)']';
        var reader = new Utf8JsonReader(new ReadOnlySpan<byte>(_values, 0, _valuesLength), readerOptions);
        // This document owns exactly sized arrays rather than pooled ones, so the model never has to dispose it.
        JsonElement values = JsonDocument.ParseValue(ref reader).RootElement;
        int index = 0;
        foreach (JsonElement value in values.EnumerateArray()) {
            ValueTarget target = _targets.Items[index++];
            if (target.Properties != null) target.Properties[target.Index] = new KeyValuePair<string, JsonElement>(target.Properties[target.Index].Key, value);
        }
    }

    private readonly struct PendingProperty {
        internal PendingProperty(string name, int valueIndex) {
            Name = name;
            ValueIndex = valueIndex;
        }

        internal string Name { get; }
        internal int ValueIndex { get; }
    }

    private readonly struct ValueTarget {
        internal ValueTarget(KeyValuePair<string, JsonElement>[] properties, int index) {
            Properties = properties;
            Index = index;
        }

        internal KeyValuePair<string, JsonElement>[]? Properties { get; }
        internal int Index { get; }
    }

    // The pending properties of one open object. Objects with many properties get an index, so finding a repeated
    // name stays cheap. Positions are relative to the object's first property.
    private struct PropertyBag {
        internal PropertyBag(int start) {
            Start = start;
            Positions = null;
        }

        internal int Start { get; }
        internal Dictionary<string, int>? Positions { get; private set; }

        internal int Find(Span<PendingProperty> properties, string name) {
            if (Positions != null) return Positions.TryGetValue(name, out int position) ? position : -1;
            for (int i = Start; i < properties.Length; i++) {
                if (string.Equals(properties[i].Name, name, StringComparison.Ordinal)) return i - Start;
            }
            return -1;
        }

        internal void Added(Span<PendingProperty> properties) {
            int count = properties.Length - Start;
            if (Positions != null) {
                Positions.Add(properties[properties.Length - 1].Name, count - 1);
            } else if (count > AdfJsonProperties.MaxUnindexedCount) {
                Positions = new Dictionary<string, int>(StringComparer.Ordinal);
                for (int i = 0; i < count; i++) Positions.Add(properties[Start + i].Name, i);
            }
        }
    }

    private struct PooledStack<T> {
        private T[]? _items;

        internal int Count { get; private set; }

        internal readonly Span<T> Items => new(_items, 0, Count);

        internal void Push(T item) {
            if (_items == null) {
                _items = ArrayPool<T>.Shared.Rent(64);
            } else if (Count == _items.Length) {
                T[] larger = ArrayPool<T>.Shared.Rent(Count * 2);
                Items.CopyTo(larger);
                ArrayPool<T>.Shared.Return(_items, clearArray: true);
                _items = larger;
            }
            _items[Count++] = item;
        }

        internal void Drop(int count) => Count -= count;

        internal List<T> PopTo(int start) {
            var popped = new List<T>(Count - start);
            foreach (T item in Items.Slice(start)) popped.Add(item);
            Count = start;
            return popped;
        }

        internal void Release() {
            if (_items != null) ArrayPool<T>.Shared.Return(_items, clearArray: true);
            _items = null;
            Count = 0;
        }
    }
}
