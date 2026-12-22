using System.Text;
using System.Text.Json;

namespace OfficeIMO.Adf;

internal static class AdfJsonSerializer {
    private enum PropertySet { Root, Node, Mark }

    private static readonly JsonEncodedText VersionName = JsonEncodedText.Encode("version");
    private static readonly JsonEncodedText TypeName = JsonEncodedText.Encode("type");
    private static readonly JsonEncodedText TextName = JsonEncodedText.Encode("text");
    private static readonly JsonEncodedText AttributesName = JsonEncodedText.Encode("attrs");
    private static readonly JsonEncodedText ContentName = JsonEncodedText.Encode("content");
    private static readonly JsonEncodedText MarksName = JsonEncodedText.Encode("marks");

    internal static AdfDocument Parse(string json, AdfProcessingOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(json);
        options ??= new AdfProcessingOptions();
        int utf8Length = AdfGraphGuard.Input(json, options);
        AdfDocument document = AdfJsonReader.Parse(json, utf8Length, options);
        AdfGraphSafety.EnsureSafe(document, options);
        return document;
    }

    internal static string Serialize(AdfDocument document, bool indented, AdfProcessingOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        options ??= new AdfProcessingOptions();
        AdfGraphSafety.EnsureSafe(document, options);
        CancellationToken cancellationToken = options.CancellationToken;

        using var output = new AdfJsonOutputBuffer(options);
        using (var writer = new Utf8JsonWriter(output, new JsonWriterOptions { Indented = indented, MaxDepth = options.MaxDepth * 3 + 8 })) {
            writer.WriteStartObject();
            writer.WriteNumber(VersionName, document.Version);
            writer.WriteString(TypeName, document.Type);
            writer.WriteStartArray(ContentName);
            for (int i = 0; i < document.ContentItems.Count; i++) WriteNode(writer, document.ContentItems[i], cancellationToken);
            writer.WriteEndArray();
            WriteExtensionProperties(writer, document.ExtensionItems, PropertySet.Root, cancellationToken);
            writer.WriteEndObject();
        }

        return output.GetText();
    }

    private static void WriteNode(Utf8JsonWriter writer, AdfNode node, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (node == null) throw new InvalidOperationException("ADF content cannot contain null nodes.");
        writer.WriteStartObject();
        writer.WriteString(TypeName, node.Type);
        if (node.AttributeItems.Count > 0 || node.IncludeEmptyAttributes) WriteAttributes(writer, node.AttributeItems, cancellationToken);
        if (node.Text != null) writer.WriteString(TextName, node.Text);
        IReadOnlyList<AdfMark> marks = node.MarkItems;
        if (marks.Count > 0 || node.IncludeEmptyMarks) {
            writer.WriteStartArray(MarksName);
            for (int i = 0; i < marks.Count; i++) WriteMark(writer, marks[i], cancellationToken);
            writer.WriteEndArray();
        }
        IReadOnlyList<AdfNode> content = node.ContentItems;
        if (content.Count > 0 || node.IncludeEmptyContent || AdfNodeShape.RequiresContent(node.Type)) {
            writer.WriteStartArray(ContentName);
            for (int i = 0; i < content.Count; i++) WriteNode(writer, content[i], cancellationToken);
            writer.WriteEndArray();
        }
        WriteExtensionProperties(writer, node.ExtensionItems, PropertySet.Node, cancellationToken);
        writer.WriteEndObject();
    }

    private static void WriteMark(Utf8JsonWriter writer, AdfMark mark, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        writer.WriteStartObject();
        writer.WriteString(TypeName, mark.Type);
        if (mark.AttributeItems.Count > 0 || mark.IncludeEmptyAttributes) WriteAttributes(writer, mark.AttributeItems, cancellationToken);
        WriteExtensionProperties(writer, mark.ExtensionItems, PropertySet.Mark, cancellationToken);
        writer.WriteEndObject();
    }

    private static void WriteAttributes(Utf8JsonWriter writer, AdfJsonProperties values, CancellationToken cancellationToken) {
        writer.WriteStartObject(AttributesName);
        foreach (KeyValuePair<string, JsonElement> value in values) WriteProperty(writer, value, cancellationToken);
        writer.WriteEndObject();
    }

    private static void WriteExtensionProperties(Utf8JsonWriter writer, AdfJsonProperties values, PropertySet propertySet, CancellationToken cancellationToken) {
        foreach (KeyValuePair<string, JsonElement> value in values) {
            if (!IsKnownProperty(value.Key, propertySet)) WriteProperty(writer, value, cancellationToken);
        }
    }

    private static void WriteProperty(Utf8JsonWriter writer, KeyValuePair<string, JsonElement> property, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        writer.WritePropertyName(property.Key);
        property.Value.WriteTo(writer);
    }

    private static bool IsKnownProperty(string name, PropertySet propertySet) => propertySet switch {
        PropertySet.Root => name is "version" or "type" or "content",
        PropertySet.Node => name is "type" or "text" or "attrs" or "content" or "marks",
        PropertySet.Mark => name is "type" or "attrs",
        _ => false,
    };
}
