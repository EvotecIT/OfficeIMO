using System.Collections;
using System.Diagnostics.CodeAnalysis;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization.Metadata;
using OfficeIMO.Markdown;

namespace OfficeIMO.Adf;

/// <summary>
/// Represents an Atlas Document Format document while retaining fields that OfficeIMO does not yet understand.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class AdfDocument {
    private List<AdfNode>? _content;
    private Dictionary<string, JsonElement>? _extensionData;

    internal AdfDocument() {
    }

    internal AdfDocument(IEnumerable<AdfNode>? content) {
        if (content != null) {
            foreach (AdfNode node in content) AddContent(node);
        }
    }

    /// <summary>Creates an ADF document, empty or with the supplied top-level nodes.</summary>
    public static AdfDocument Create(IEnumerable<AdfNode>? content = null) => new AdfDocument(content);

    /// <summary>ADF schema version.</summary>
    public int Version { get; set; } = 1;

    /// <summary>Root node type. A normal ADF document uses <c>doc</c>.</summary>
    public string Type { get; set; } = "doc";

    /// <summary>Top-level document nodes. Use <see cref="AddContent"/> and <see cref="RemoveContent"/> to change them.</summary>
    public IReadOnlyList<AdfNode> Content => ContentItems;

    /// <summary>Unknown root properties retained during parse/write round trips. Use <see cref="SetExtensionData"/> and <see cref="RemoveExtensionData"/> to change them.</summary>
    public IReadOnlyDictionary<string, JsonElement> ExtensionData => ExtensionItems;

    internal IReadOnlyList<AdfNode> ContentItems => _content ?? (IReadOnlyList<AdfNode>)Array.Empty<AdfNode>();
    internal List<AdfNode> ContentList => _content ??= new List<AdfNode>();
    internal IReadOnlyDictionary<string, JsonElement> ExtensionItems =>
        _extensionData ?? (IReadOnlyDictionary<string, JsonElement>)EmptyJsonValues.Instance;
    internal void AddExtension(string name, JsonElement value) =>
        (_extensionData ??= new Dictionary<string, JsonElement>(StringComparer.Ordinal))[name] = value;

    /// <summary>Adds a top-level node, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added node.</returns>
    public AdfNode AddContent(AdfNode node, int? index = null) => ContentList.AddChild(node, index, nameof(node));

    /// <summary>Removes a top-level node.</summary>
    /// <returns><c>true</c> when the node was part of the document.</returns>
    public bool RemoveContent(AdfNode node) => _content?.Remove(node) == true;

    /// <summary>Sets an unknown root property that is written back as-is.</summary>
    public void SetExtensionData(string name, JsonElement value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        AddExtension(name, value.Clone());
    }

    /// <summary>Removes an unknown root property.</summary>
    /// <returns><c>true</c> when the property was present.</returns>
    public bool RemoveExtensionData(string name) => _extensionData?.Remove(name) == true;

    /// <summary>Parses an ADF JSON document and retains unrecognized fields for round trips.</summary>
    /// <remarks>Parsing checks JSON shape and required fields; call <see cref="Validate"/> to inspect ADF structural rules.
    /// Null options use the default resource limits.</remarks>
    /// <param name="text">The ADF JSON text.</param>
    /// <param name="options">Input, graph and text limits, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Observed at ADF traversal boundaries.</param>
    public static AdfDocument Parse(string text, AdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        AdfDocument document = AdfJsonSerializer.Parse(text, AdfProcessingOptions.Snapshot(options, cancellationToken));
        options?.OnReport?.Invoke(new AdfConversionReport(Array.Empty<AdfConversionDiagnostic>()));
        return document;
    }

    /// <summary>Serializes this document to ADF JSON without performing structural validation.</summary>
    /// <remarks>Default graph limits are 64 levels and 100,000 nodes and marks. Null values and ancestor cycles are rejected.</remarks>
    public string ToJson(AdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        string json = AdfJsonSerializer.Serialize(this, options?.Indented == true, AdfProcessingOptions.Snapshot(ValidatedLimits(options), cancellationToken));
        options?.OnReport?.Invoke(new AdfConversionReport(Array.Empty<AdfConversionDiagnostic>()));
        return json;
    }

    private static AdfProcessingOptions? ValidatedLimits(AdfSaveOptions? options) {
        options?.Validate();
        return options?.Limits;
    }

    /// <summary>Validates the ADF contract. Null options check the structure without rejecting unknown node or mark types.</summary>
    /// <remarks>Pass <see cref="AdfValidationOptions"/> to select the bundled full-schema contract or a destination policy; plain
    /// limits check the structure.</remarks>
    public AdfValidationResult Validate(AdfProcessingOptions? options = null, CancellationToken cancellationToken = default) {
        AdfProcessingOptions processing = AdfProcessingOptions.Snapshot(options, cancellationToken);
        if (processing is not AdfValidationOptions validation) return AdfValidator.Validate(this, processing);
        if (validation.MaxSchemaEvaluations < 1) throw new ArgumentOutOfRangeException(nameof(options), "MaxSchemaEvaluations must be positive.");
        AdfValidationResult result = validation.Profile switch {
            AdfValidationProfile.ForwardCompatible => AdfValidator.Validate(this, processing),
            AdfValidationProfile.FullSchema => AdfPinnedSchema.Validate(this, validation.MaxSchemaEvaluations, processing),
            _ => throw new ArgumentOutOfRangeException(nameof(options), "Unknown ADF validation profile.")
        };
        return validation.DestinationPolicy?.Validate(this, result, cancellationToken) ?? result;
    }
}

/// <summary>An ADF content node.</summary>
[PowerForge.Fluent.Fluent]
public sealed class AdfNode {
    private List<AdfNode>? _content;
    private List<AdfMark>? _marks;
    private Dictionary<string, JsonElement>? _attributes;
    private Dictionary<string, JsonElement>? _extensionData;

    /// <summary>Creates an ADF node, optionally with child nodes.</summary>
    public AdfNode(string type, IEnumerable<AdfNode>? content = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(type);
        Type = type;
        if (content != null) {
            foreach (AdfNode node in content) AddContent(node);
        }
    }

    /// <summary>Node type such as <c>paragraph</c>, <c>heading</c>, or <c>text</c>.</summary>
    public string Type { get; set; }

    /// <summary>Text payload for text nodes.</summary>
    public string? Text { get; set; }

    /// <summary>Includes an empty attributes object when no attributes are set. Parsing retains explicit source presence.</summary>
    public bool IncludeEmptyAttributes { get; set; }
    /// <summary>Includes an empty content array when there are no children. Parsing retains explicit source presence.</summary>
    public bool IncludeEmptyContent { get; set; }
    /// <summary>Includes an empty marks array when there are no marks. Parsing retains explicit source presence.</summary>
    public bool IncludeEmptyMarks { get; set; }

    /// <summary>Child nodes. Use <see cref="AddContent"/> and <see cref="RemoveContent"/> to change them.</summary>
    public IReadOnlyList<AdfNode> Content => ContentItems;

    /// <summary>Marks applied to a text node. Use <see cref="AddMark"/> and <see cref="RemoveMark"/> to change them.</summary>
    public IReadOnlyList<AdfMark> Marks => MarkItems;

    /// <summary>Node attributes retained as arbitrary JSON values. Use <c>SetAttribute</c> and <see cref="RemoveAttribute"/> to change them.</summary>
    public IReadOnlyDictionary<string, JsonElement> Attributes => AttributeItems;

    /// <summary>Unknown node properties retained during parse/write round trips. Use <see cref="SetExtensionData"/> and <see cref="RemoveExtensionData"/> to change them.</summary>
    public IReadOnlyDictionary<string, JsonElement> ExtensionData => ExtensionItems;

    internal IReadOnlyList<AdfNode> ContentItems => _content ?? (IReadOnlyList<AdfNode>)Array.Empty<AdfNode>();
    internal List<AdfNode> ContentList => _content ??= new List<AdfNode>();
    internal IReadOnlyList<AdfMark> MarkItems => _marks ?? (IReadOnlyList<AdfMark>)Array.Empty<AdfMark>();
    internal List<AdfMark> MarkList => _marks ??= new List<AdfMark>();

    /// <summary>Adds a child node, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added node.</returns>
    public AdfNode AddContent(AdfNode node, int? index = null) => ContentList.AddChild(node, index, nameof(node));

    /// <summary>Removes a child node.</summary>
    /// <returns><c>true</c> when the node was a child of this node.</returns>
    public bool RemoveContent(AdfNode node) => _content?.Remove(node) == true;

    /// <summary>Adds a mark, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added mark.</returns>
    public AdfMark AddMark(AdfMark mark, int? index = null) => MarkList.AddChild(mark, index, nameof(mark));

    /// <summary>Removes a mark.</summary>
    /// <returns><c>true</c> when the mark was applied to this node.</returns>
    public bool RemoveMark(AdfMark mark) => _marks?.Remove(mark) == true;

    /// <summary>Removes an attribute.</summary>
    /// <returns><c>true</c> when the attribute was present.</returns>
    public bool RemoveAttribute(string name) => _attributes?.Remove(name) == true;

    /// <summary>Sets an unknown node property that is written back as-is.</summary>
    public void SetExtensionData(string name, JsonElement value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        AddExtension(name, value.Clone());
    }

    /// <summary>Removes an unknown node property.</summary>
    /// <returns><c>true</c> when the property was present.</returns>
    public bool RemoveExtensionData(string name) => _extensionData?.Remove(name) == true;
    internal IReadOnlyDictionary<string, JsonElement> AttributeItems =>
        _attributes ?? (IReadOnlyDictionary<string, JsonElement>)EmptyJsonValues.Instance;
    internal IReadOnlyDictionary<string, JsonElement> ExtensionItems =>
        _extensionData ?? (IReadOnlyDictionary<string, JsonElement>)EmptyJsonValues.Instance;
    internal void AddAttribute(string name, JsonElement value) =>
        (_attributes ??= new Dictionary<string, JsonElement>(StringComparer.Ordinal))[name] = value;
    internal void AddExtension(string name, JsonElement value) =>
        (_extensionData ??= new Dictionary<string, JsonElement>(StringComparer.Ordinal))[name] = value;

    /// <summary>Creates a text node.</summary>
    public static AdfNode TextNode(string text, IEnumerable<AdfMark>? marks = null) {
        var node = new AdfNode("text") { Text = text ?? string.Empty };
        if (marks != null) foreach (AdfMark mark in marks) node.AddMark(mark);
        return node;
    }

    /// <summary>Sets a JSON-compatible attribute value.</summary>
    public AdfNode SetAttribute<T>(string name, T value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        AddAttribute(name, AdfJsonValue.Create(value));
        return this;
    }

    /// <summary>Sets a custom attribute using source-generated JSON metadata.</summary>
    public AdfNode SetAttribute<T>(string name, T value, JsonTypeInfo<T> typeInfo) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(typeInfo);
        AddAttribute(name, JsonSerializer.SerializeToElement(value, typeInfo).Clone());
        return this;
    }

    /// <summary>Gets a string attribute when present.</summary>
    public string? GetStringAttribute(string name) =>
        _attributes != null && _attributes.TryGetValue(name, out JsonElement value) && value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;

    /// <summary>Gets an integer attribute when present.</summary>
    public int? GetInt32Attribute(string name) =>
        _attributes != null && _attributes.TryGetValue(name, out JsonElement value) && AdfJsonValue.TryGetInt32(value, out int result)
            ? result
            : null;
}

/// <summary>An ADF text mark such as strong, emphasis, code, or link.</summary>
[PowerForge.Fluent.Fluent]
public sealed class AdfMark {
    private Dictionary<string, JsonElement>? _attributes;
    private Dictionary<string, JsonElement>? _extensionData;

    /// <summary>Creates an ADF mark.</summary>
    public AdfMark(string type) {
        ArgumentException.ThrowIfNullOrWhiteSpace(type);
        Type = type;
    }

    /// <summary>Mark type.</summary>
    public string Type { get; set; }

    /// <summary>Includes an empty attributes object when no attributes are set. Parsing retains explicit source presence.</summary>
    public bool IncludeEmptyAttributes { get; set; }

    /// <summary>Mark attributes retained as arbitrary JSON values. Use <c>SetAttribute</c> and <see cref="RemoveAttribute"/> to change them.</summary>
    public IReadOnlyDictionary<string, JsonElement> Attributes => AttributeItems;

    /// <summary>Unknown mark properties retained during parse/write round trips. Use <see cref="SetExtensionData"/> and <see cref="RemoveExtensionData"/> to change them.</summary>
    public IReadOnlyDictionary<string, JsonElement> ExtensionData => ExtensionItems;

    /// <summary>Removes an attribute.</summary>
    /// <returns><c>true</c> when the attribute was present.</returns>
    public bool RemoveAttribute(string name) => _attributes?.Remove(name) == true;

    /// <summary>Sets an unknown mark property that is written back as-is.</summary>
    public void SetExtensionData(string name, JsonElement value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        AddExtension(name, value.Clone());
    }

    /// <summary>Removes an unknown mark property.</summary>
    /// <returns><c>true</c> when the property was present.</returns>
    public bool RemoveExtensionData(string name) => _extensionData?.Remove(name) == true;

    internal IReadOnlyDictionary<string, JsonElement> AttributeItems =>
        _attributes ?? (IReadOnlyDictionary<string, JsonElement>)EmptyJsonValues.Instance;
    internal IReadOnlyDictionary<string, JsonElement> ExtensionItems =>
        _extensionData ?? (IReadOnlyDictionary<string, JsonElement>)EmptyJsonValues.Instance;
    internal void AddAttribute(string name, JsonElement value) =>
        (_attributes ??= new Dictionary<string, JsonElement>(StringComparer.Ordinal))[name] = value;
    internal void AddExtension(string name, JsonElement value) =>
        (_extensionData ??= new Dictionary<string, JsonElement>(StringComparer.Ordinal))[name] = value;

    /// <summary>Sets a JSON-compatible mark attribute.</summary>
    public AdfMark SetAttribute<T>(string name, T value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        AddAttribute(name, AdfJsonValue.Create(value));
        return this;
    }

    /// <summary>Sets a custom mark attribute using source-generated JSON metadata.</summary>
    public AdfMark SetAttribute<T>(string name, T value, JsonTypeInfo<T> typeInfo) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(typeInfo);
        AddAttribute(name, JsonSerializer.SerializeToElement(value, typeInfo).Clone());
        return this;
    }

    /// <summary>Gets a string attribute when present.</summary>
    public string? GetStringAttribute(string name) =>
        _attributes != null && _attributes.TryGetValue(name, out JsonElement value) && value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;
}

internal sealed class EmptyJsonValues : IReadOnlyDictionary<string, JsonElement> {
    internal static readonly EmptyJsonValues Instance = new();

    private EmptyJsonValues() { }

    public int Count => 0;
    public IEnumerable<string> Keys => Array.Empty<string>();
    public IEnumerable<JsonElement> Values => Array.Empty<JsonElement>();
    public JsonElement this[string key] => throw new KeyNotFoundException();
    public bool ContainsKey(string key) => false;
    public bool TryGetValue(string key, out JsonElement value) {
        value = default;
        return false;
    }
    public IEnumerator<KeyValuePair<string, JsonElement>> GetEnumerator() =>
        Enumerable.Empty<KeyValuePair<string, JsonElement>>().GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

internal static class AdfJsonValue {
    internal static bool TryGetInt32(JsonElement value, out int result) {
        result = 0;
        if (value.ValueKind != JsonValueKind.Number) return false;
        if (value.TryGetInt32(out result)) return true;
        if (!value.TryGetDecimal(out decimal number) || number != decimal.Truncate(number) || number < int.MinValue || number > int.MaxValue) return false;
        result = (int)number;
        return true;
    }
    internal static JsonElement Create(object? value) {
        if (value is JsonElement element) return element.Clone();
        if (value is JsonDocument document) return document.RootElement.Clone();

        JsonNode? node = CreateNode(value);
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer)) {
            if (node == null) writer.WriteNullValue();
            else node.WriteTo(writer);
        }
        using JsonDocument parsed = JsonDocument.Parse(buffer.ToArray());
        return parsed.RootElement.Clone();
    }

    private static JsonNode? CreateNode(object? value) {
        if (value == null) return null;
        if (value is JsonNode node) return node.DeepClone();
        if (value is string text) return JsonValue.Create(text);
        if (value is bool boolean) return JsonValue.Create(boolean);
        if (value is byte byteValue) return JsonValue.Create(byteValue);
        if (value is sbyte signedByteValue) return JsonValue.Create(signedByteValue);
        if (value is short shortValue) return JsonValue.Create(shortValue);
        if (value is ushort unsignedShortValue) return JsonValue.Create(unsignedShortValue);
        if (value is int intValue) return JsonValue.Create(intValue);
        if (value is uint unsignedIntValue) return JsonValue.Create(unsignedIntValue);
        if (value is long longValue) return JsonValue.Create(longValue);
        if (value is ulong unsignedLongValue) return JsonValue.Create(unsignedLongValue);
        if (value is float floatValue) return JsonValue.Create(floatValue);
        if (value is double doubleValue) return JsonValue.Create(doubleValue);
        if (value is decimal decimalValue) return JsonValue.Create(decimalValue);
        if (value is char character) return JsonValue.Create(character.ToString());
        if (value is Guid guid) return JsonValue.Create(guid);
        if (value is DateTime dateTime) return JsonValue.Create(dateTime);
        if (value is DateTimeOffset dateTimeOffset) return JsonValue.Create(dateTimeOffset);
        if (value is Uri uri) return JsonValue.Create(uri.ToString());

        if (value is IReadOnlyDictionary<string, object?> readOnlyDictionary) {
            var result = new JsonObject();
            foreach (KeyValuePair<string, object?> entry in readOnlyDictionary) {
                result[entry.Key] = CreateNode(entry.Value);
            }
            return result;
        }

        if (value is IDictionary dictionary) {
            var result = new JsonObject();
            foreach (DictionaryEntry entry in dictionary) {
                if (entry.Key is not string key) throw new NotSupportedException("ADF JSON object keys must be strings.");
                result[key] = CreateNode(entry.Value);
            }
            return result;
        }

        if (value is IEnumerable sequence) {
            var result = new JsonArray();
            foreach (object? item in sequence) result.Add(CreateNode(item));
            return result;
        }

        return CreateNodeWithRuntimeSerializer(value);
    }

    [UnconditionalSuppressMessage("Trimming", "IL2026",
        Justification = "This compatibility branch is reached only on dynamic-code runtimes. NativeAOT callers use JSON-compatible scalar/collection values or the JsonTypeInfo overload.")]
    [UnconditionalSuppressMessage("AOT", "IL3050",
        Justification = "This compatibility branch is reached only on dynamic-code runtimes. NativeAOT callers use JSON-compatible scalar/collection values or the JsonTypeInfo overload.")]
    private static JsonNode? CreateNodeWithRuntimeSerializer(object value) {
#if NET5_0_OR_GREATER
        if (!RuntimeFeature.IsDynamicCodeSupported) {
            throw new NotSupportedException($"ADF attribute type '{value.GetType().FullName}' needs the SetAttribute overload with source-generated JsonTypeInfo metadata in NativeAOT applications.");
        }
#endif
        return JsonSerializer.SerializeToNode(value, value.GetType());
    }
}
