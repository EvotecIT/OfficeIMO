using System.Numerics;
using System.Runtime.CompilerServices;
using OfficeIMO.Json;

namespace OfficeIMO.Yaml;

/// <summary>
/// Projects the document model to JSON data without losing source locations. The legacy projection coerces keys
/// and unsupported scalars, while the checked projection reports unsupported constructs before schema evaluation.
/// </summary>
internal sealed class YamlJsonData {
    private const int MaxDepth = 512;
    private readonly ProjectionMode _mode;
    private readonly CancellationToken _cancellationToken;
    private Dictionary<YamlNode, KeyValuePair<JsonData, int>>? _anchored;
    private HashSet<YamlNode>? _activeAnchors;

    private bool CheckedProjection => _mode != ProjectionMode.Legacy;

    private YamlJsonData(ProjectionMode mode = ProjectionMode.Legacy, CancellationToken cancellationToken = default) {
        _mode = mode;
        _cancellationToken = cancellationToken;
    }

    public static JsonData Convert(YamlNode? node) =>
        node is null ? JsonData.CreateNull() : new YamlJsonData().ConvertNode(node, 0, null, out _);

    /// <summary>Projects a YAML value for schema validation or external JSON output, stopping on the first lossy value.</summary>
    public static bool TryConvert(YamlNode node, out JsonData? value, out JsonSchemaFinding? finding) =>
        TryConvert(node, ProjectionMode.StrictJson, out value, out finding, default);

    private static bool TryConvert(YamlNode? node, ProjectionMode mode, out JsonData? value, out JsonSchemaFinding? finding,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        try {
            value = node is null ? JsonData.CreateNull() : new YamlJsonData(mode, cancellationToken).ConvertNode(node, 0, null, out _);
            finding = null;
            return true;
        } catch (ProjectionException failure) {
            value = null;
            finding = failure.Finding;
            return false;
        }
    }

    /// <summary>Returns a positioned projection finding in the same result shape as a schema finding.</summary>
    public static JsonSchemaValidationResult Validate(YamlNode? node, JsonSchema schema, CancellationToken cancellationToken = default) {
        if (TryConvert(node, ProjectionMode.Schema, out JsonData? value, out JsonSchemaFinding? finding, cancellationToken)) {
            return schema.Validate(value!);
        }
        return new JsonSchemaValidationResult(Array.AsReadOnly(new[] { finding! }), truncated: false, Array.Empty<string>());
    }

    /// <summary>Converts a node at <paramref name="depth"/> and returns the height of its projected value.</summary>
    private JsonData ConvertNode(YamlNode node, int depth, JsonPointerPath? path, out int height) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (depth > MaxDepth) throw DepthExceeded(node, path);
        YamlNode resolved = node.Resolved;
        bool shared = resolved.Anchor is not null;
        // An alias shares its anchor's value and location. The reused value still counts its full nesting.
        if (shared && _anchored is not null && _anchored.TryGetValue(resolved, out KeyValuePair<JsonData, int> existing)) {
            height = existing.Value;
            if (depth + height > MaxDepth) throw DepthExceeded(node, path);
            return existing.Key;
        }
        if (CheckedProjection && shared && !(_activeAnchors ??= new HashSet<YamlNode>(ReferenceComparer.Instance)).Add(resolved)) {
            throw ProjectionFailure(node, path, "A recursive YAML alias cannot be represented in JSON.");
        }
        height = 0;
        JsonData value = resolved switch {
            YamlScalar scalar => CheckedProjection ? ConvertCheckedScalar(scalar, path) : ConvertScalar(scalar, Locate(resolved)),
            YamlSequence sequence => ConvertSequence(sequence, depth, path, out height),
            YamlMapping mapping => ConvertMapping(mapping, depth, path, out height),
            _ => JsonData.CreateNull(Locate(node))
        };
        if (shared) {
            _activeAnchors?.Remove(resolved);
            (_anchored ??= new Dictionary<YamlNode, KeyValuePair<JsonData, int>>(ReferenceComparer.Instance))[resolved] = new KeyValuePair<JsonData, int>(value, height);
        }
        return value;
    }

    private Exception DepthExceeded(YamlNode node, JsonPointerPath? path) {
        string message = "The YAML value nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture) + " levels, or an alias refers to a node that contains it.";
        return CheckedProjection ? ProjectionFailure(node, path, message) : new InvalidOperationException(message);
    }

    private static ProjectionException ProjectionFailure(YamlNode node, JsonPointerPath? path, string message) =>
        new ProjectionException(new JsonSchemaFinding(JsonPointerPath.Format(path), string.Empty, "projection", message, JsonData.CreateNull(Locate(node))));

    private static JsonDataLocation Locate(YamlNode node) {
        OfficeTextPosition start = node.Start;
        return new JsonDataLocation(start.Line, start.Column, node);
    }

    private static JsonData ConvertScalar(YamlScalar scalar, JsonDataLocation location) {
        switch (scalar.Kind) {
            case YamlScalarKind.Null:
                if (scalar.IsNull) return JsonData.CreateNull(location);
                break;
            case YamlScalarKind.Boolean:
                if (scalar.TryGetValue(out bool flag)) return JsonData.CreateBoolean(flag, location);
                break;
            case YamlScalarKind.Integer:
                // An explicit !!int tag on text that is not integer syntax, such as 1.5, keeps the text.
                if (!YamlSchemaResolver.IsInteger(scalar.Value.AsSpan(), scalar.Schema)) break;
                if (scalar.TryGetValue(out decimal exact)) return JsonData.CreateNumber(exact, location);
                if (YamlSchemaResolver.IsPlainDecimal(scalar.Value.AsSpan(), scalar.Schema)) return JsonData.ParseNumber(scalar.Value, location);
                // Decimal integers beyond decimal range stay exact, as the untyped reader keeps them as BigInteger.
                if (YamlBigIntegerConverter.TryParse(scalar.Value.AsSpan(), out BigInteger big)) {
                    return JsonData.ParseNumber(big.ToString(CultureInfo.InvariantCulture), location);
                }
                if (scalar.TryGetValue(out double large)) return JsonData.CreateNumber(large, location);
                break;
            case YamlScalarKind.Float:
                if (scalar.TryGetValue(out double number)) return JsonData.CreateNumber(number, location);
                break;
        }
        // Strings, timestamps, custom tags and scalars a tag claims but cannot hold keep their text.
        return JsonData.CreateString(scalar.Value, location);
    }

    private JsonData ConvertCheckedScalar(YamlScalar scalar, JsonPointerPath? path) {
        JsonDataLocation location = Locate(scalar);
        switch (scalar.Kind) {
            case YamlScalarKind.String:
                return JsonData.CreateString(CheckText(scalar, scalar, path), location);
            case YamlScalarKind.Null:
                if (scalar.IsNull) return JsonData.CreateNull(location);
                break;
            case YamlScalarKind.Boolean:
                if (scalar.TryGetValue(out bool flag)) return JsonData.CreateBoolean(flag, location);
                break;
            case YamlScalarKind.Integer:
                if (YamlSchemaResolver.TryParseInt64(scalar.ValueSpan, scalar.NumericSchema, out long integer)) {
                    return JsonData.CreateNumber(integer, location);
                }
                if (YamlSchemaResolver.IsInteger(scalar.ValueSpan, scalar.NumericSchema) && YamlSchemaResolver.IsPlainDecimal(scalar.ValueSpan, scalar.NumericSchema)) {
                    return JsonData.ParseNumber(scalar.Value, location);
                }
                if (YamlSchemaResolver.TryParseBigInteger(scalar.ValueSpan, scalar.NumericSchema, out BigInteger big)) {
                    return JsonData.ParseNumber(big.ToString(CultureInfo.InvariantCulture), location);
                }
                break;
            case YamlScalarKind.Float:
                if (YamlSchemaResolver.GetFloatNumberText(scalar.ValueSpan, scalar.NumericSchema) is string number) {
                    return ConvertCheckedFloat(scalar, number, path, location);
                }
                break;
            case YamlScalarKind.Timestamp when _mode == ProjectionMode.Schema:
            case YamlScalarKind.Custom when _mode == ProjectionMode.Schema:
                // JSON Schema has historically evaluated the text of these scalar types as JSON strings.
                return JsonData.CreateString(CheckText(scalar, scalar, path), location);
            case YamlScalarKind.Timestamp:
                throw ProjectionFailure(scalar, path, "A YAML timestamp requires an explicit string to be represented in JSON.");
            default:
                throw ProjectionFailure(scalar, path, "This YAML scalar type or tag cannot be represented in JSON.");
        }
        if (_mode == ProjectionMode.Schema && scalar.Tag is not null) {
            return JsonData.CreateString(CheckText(scalar, scalar, path), location);
        }
        throw ProjectionFailure(scalar, path, "The YAML scalar value does not match its tag.");
    }

    private static JsonData ConvertCheckedFloat(YamlScalar scalar, string number, JsonPointerPath? path, JsonDataLocation location) {
        // Preserve the decimal value for evaluation, including values outside the range or precision of a double.
        try {
            JsonData value = JsonData.ParseNumber(number, location);
            if (!value.HasExact) throw ProjectionFailure(scalar, path, "A non-finite YAML number cannot be represented in JSON.");
            return value;
        } catch (FormatException) {
            throw ProjectionFailure(scalar, path, "The YAML number is non-finite or exceeds the supported JSON number range.");
        }
    }

    private JsonData ConvertSequence(YamlSequence sequence, int depth, JsonPointerPath? path, out int height) {
        CheckCollectionTag(sequence, YamlSchemaResolver.TagPrefix + "seq", path);
        var items = new JsonData[sequence.Count];
        height = 1;
        for (int i = 0; i < items.Length; i++) {
            JsonPointerPath? childPath = CheckedProjection ? JsonPointerPath.Child(path, i) : null;
            items[i] = ConvertNode(sequence[i], depth + 1, childPath, out int child);
            height = Math.Max(height, child + 1);
        }
        return JsonData.CreateArray(items, Locate(sequence));
    }

    private JsonData ConvertMapping(YamlMapping mapping, int depth, JsonPointerPath? path, out int height) {
        CheckCollectionTag(mapping, YamlSchemaResolver.TagPrefix + "map", path);
        height = 1;
        var properties = new List<KeyValuePair<string, JsonData>>(mapping.Count);
        var seen = new Dictionary<string, int>(StringComparer.Ordinal);
        bool firstWins = mapping.Document?.DuplicateKeys == YamlDuplicateKeyPolicy.FirstWins;
        List<YamlNode>? merges = null;
        for (int i = 0; i < mapping.Count; i++) {
            YamlMappingEntry entry = mapping[i];
            if (mapping.IsMergeKeyAt(i)) {
                (merges ??= new List<YamlNode>()).Add(entry.Value);
                continue;
            }
            string key = CheckedProjection ? CheckKey(entry.Key, path) : KeyText(entry.Key);
            JsonPointerPath? childPath = CheckedProjection ? JsonPointerPath.Child(path, key) : null;
            if (seen.TryGetValue(key, out int index)) {
                if (CheckedProjection) {
                    throw ProjectionFailure(entry.Key, childPath, "Multiple YAML entries would become the same JSON property.");
                }
                if (!firstWins) properties[index] = new KeyValuePair<string, JsonData>(key, ConvertChild(entry.Value, depth, childPath, ref height));
                continue;
            }
            seen.Add(key, properties.Count);
            properties.Add(new KeyValuePair<string, JsonData>(key, ConvertChild(entry.Value, depth, childPath, ref height)));
        }
        if (merges is not null) {
            // The mapping's own keys win, then merged mappings in order.
            JsonPointerPath? mergePath = CheckedProjection ? JsonPointerPath.Child(path, "<<") : null;
            foreach (YamlNode merge in merges) {
                AddMergeSources(properties, seen, merge, depth, mergePath, ref height);
            }
        }
        return JsonData.CreateObject(properties, Locate(mapping));
    }

    private void AddMergeSources(List<KeyValuePair<string, JsonData>> properties, Dictionary<string, int> seen,
        YamlNode merge, int depth, JsonPointerPath? path, ref int height) {
        switch (merge.Resolved) {
            case YamlMapping:
                AddMerged(properties, seen, ConvertChild(merge, depth, path, ref height));
                break;
            case YamlSequence list:
                CheckCollectionTag(list, YamlSchemaResolver.TagPrefix + "seq", path);
                for (int i = 0; i < list.Count; i++) {
                    YamlNode item = list[i];
                    JsonPointerPath? itemPath = CheckedProjection ? JsonPointerPath.Child(path, i) : null;
                    if (item.Resolved is YamlMapping) AddMerged(properties, seen, ConvertChild(item, depth, itemPath, ref height));
                    else if (CheckedProjection) throw ProjectionFailure(item, itemPath, "A YAML merge sequence must contain only mappings.");
                }
                break;
            default:
                if (CheckedProjection) throw ProjectionFailure(merge, path, "A YAML merge value must be a mapping or a sequence of mappings.");
                break;
        }
    }

    private void CheckCollectionTag(YamlNode node, string normalTag, JsonPointerPath? path) {
        if (CheckedProjection && node.Tag is string tag && tag != "!" && tag != normalTag) {
            throw ProjectionFailure(node, path, "This YAML collection tag cannot be represented in JSON.");
        }
    }

    private static string CheckKey(YamlNode key, JsonPointerPath? containingPath) {
        if (key.Resolved is not YamlScalar scalar) {
            throw ProjectionFailure(key, containingPath, "A YAML collection key cannot be represented as a JSON property name.");
        }
        if (scalar.Kind != YamlScalarKind.String) {
            throw ProjectionFailure(key, containingPath, "A non-string YAML key cannot be represented as a JSON property name.");
        }
        return CheckText(scalar, key, containingPath);
    }

    private static string CheckText(YamlScalar scalar, YamlNode source, JsonPointerPath? path) {
        string text = scalar.Value;
        if (!JsonText.IsWellFormedUtf16(text)) {
            throw ProjectionFailure(source, path, "Text containing an unpaired UTF-16 surrogate cannot be represented in JSON.");
        }
        return text;
    }

    private JsonData ConvertChild(YamlNode node, int depth, JsonPointerPath? path, ref int height) {
        JsonData value = ConvertNode(node, depth + 1, path, out int child);
        height = Math.Max(height, child + 1);
        return value;
    }

    private static void AddMerged(List<KeyValuePair<string, JsonData>> properties, Dictionary<string, int> seen, JsonData merged) {
        foreach (KeyValuePair<string, JsonData> property in merged.Properties) {
            if (seen.ContainsKey(property.Key)) continue;
            seen.Add(property.Key, properties.Count);
            properties.Add(property);
        }
    }

    /// <summary>Gets a scalar key's value or the flow text of a collection key, for the legacy projection.</summary>
    private static string KeyText(YamlNode key) => key.Resolved is YamlScalar scalar ? scalar.Value : key.Resolved.ToString();

    private enum ProjectionMode {
        Legacy,
        Schema,
        StrictJson
    }

    private sealed class ProjectionException : Exception {
        public ProjectionException(JsonSchemaFinding finding) : base(finding.Message) => Finding = finding;

        public JsonSchemaFinding Finding { get; }
    }

    private sealed class ReferenceComparer : IEqualityComparer<YamlNode> {
        public static readonly ReferenceComparer Instance = new ReferenceComparer();
        public bool Equals(YamlNode? x, YamlNode? y) => ReferenceEquals(x, y);
        public int GetHashCode(YamlNode obj) => RuntimeHelpers.GetHashCode(obj);
    }
}
