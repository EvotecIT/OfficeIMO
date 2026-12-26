using OfficeIMO.Core.Internal;
namespace OfficeIMO.Pdf;

/// <summary>One named scalar or multi-value AcroForm data entry.</summary>
public sealed class PdfFormDataField {
    private readonly string[] _values;
    /// <summary>Creates one form-data entry.</summary>
    public PdfFormDataField(string name, IEnumerable<string> values) {
        Guard.NotNullOrWhiteSpace(name, nameof(name)); Guard.NotNull(values, nameof(values));
        _values = values.ToArray();
        if (_values.Length == 0 || _values.Any(static value => value is null)) throw new ArgumentException("Form data fields require at least one non-null value.", nameof(values));
        Name = name;
    }
    internal PdfFormDataField(string name, IEnumerable<string> values, bool isButtonState) : this(name, values) => IsButtonState = isButtonState;
    /// <summary>True when the value is the name of a check box or radio button state rather than text.</summary>
    internal bool IsButtonState { get; }
    /// <summary>Fully qualified field name.</summary>
    public string Name { get; }
    /// <summary>Field values in source order.</summary>
    public IReadOnlyList<string> Values => Array.AsReadOnly(_values);
}

/// <summary>Named AcroForm values that can be read from and written to XFDF and FDF.</summary>
public sealed partial class PdfFormDataSet {
    /// <summary>Default maximum XFDF source length accepted before XML materialization.</summary>
    public const int DefaultMaxXfdfDocumentCharacters = 8_000_000;
    /// <summary>Maximum encoded XFDF bytes accepted before parsing, including an optional BOM.</summary>
    public const int DefaultMaxXfdfDocumentBytes = DefaultMaxXfdfDocumentCharacters * 4 + 4;
    /// <summary>Default maximum number of XFDF fields.</summary>
    public const int DefaultMaxXfdfFields = 100_000;
    /// <summary>Default maximum aggregate XFDF value length.</summary>
    public const int DefaultMaxXfdfValueCharacters = 4_000_000;

    private readonly PdfFormDataField[] _fields;
    /// <summary>Creates a unique-name data set.</summary>
    public PdfFormDataSet(IEnumerable<PdfFormDataField> fields) {
        Guard.NotNull(fields, nameof(fields)); _fields = fields.ToArray();
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (PdfFormDataField field in _fields) { Guard.NotNull(field, nameof(fields)); if (!names.Add(field.Name)) throw new ArgumentException("Form data field names must be unique: " + field.Name, nameof(fields)); }
    }
    /// <summary>Creates a data set of single values, such as one row of a table or one JSON object.</summary>
    /// <param name="values">Values by fully qualified field name.</param>
    public PdfFormDataSet(IEnumerable<KeyValuePair<string, string>> values) : this(ToFields(values)) {
    }
    private static IEnumerable<PdfFormDataField> ToFields(IEnumerable<KeyValuePair<string, string>> values) {
        Guard.NotNull(values, nameof(values));
        return values.Select(static pair => new PdfFormDataField(pair.Key, new[] { pair.Value }));
    }
    /// <summary>Data fields in deterministic source order.</summary>
    public IReadOnlyList<PdfFormDataField> Fields => Array.AsReadOnly(_fields);
    /// <summary>Converts values to the shared form-filler contract.</summary>
    public IReadOnlyDictionary<string, PdfFormFieldValue> ToFieldValues() {
        var values = new Dictionary<string, PdfFormFieldValue>(StringComparer.Ordinal);
        foreach (PdfFormDataField field in _fields) values[field.Name] = PdfFormFieldValue.FromValues(field.Values);
        return new System.Collections.ObjectModel.ReadOnlyDictionary<string, PdfFormFieldValue>(values);
    }
    /// <summary>Serializes the data set as XFDF 1.0 XML.</summary>
    public string ToXfdf() {
        using var output = new Utf8StringWriter();
        var settings = new System.Xml.XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = true, OmitXmlDeclaration = false };
        using (System.Xml.XmlWriter writer = System.Xml.XmlWriter.Create(output, settings)) {
            writer.WriteStartDocument(); writer.WriteStartElement("xfdf", "http://ns.adobe.com/xfdf/"); writer.WriteStartElement("fields");
            foreach (FieldNode node in BuildFieldTree()) WriteXfdfField(writer, node);
            writer.WriteEndElement(); writer.WriteEndElement(); writer.WriteEndDocument();
        }
        return output.ToString();
    }

    private static void WriteXfdfField(System.Xml.XmlWriter writer, FieldNode node) {
        writer.WriteStartElement("field");
        writer.WriteAttributeString("name", node.Name);
        if (node.Field is { } field) foreach (string value in field.Values) writer.WriteElementString("value", value);
        foreach (FieldNode child in node.Children) WriteXfdfField(writer, child);
        writer.WriteEndElement();
    }

    /// <summary>Nests fields by the parts of their names, as XFDF and FDF store them. A name with an empty part stays whole.</summary>
    private List<FieldNode> BuildFieldTree() {
        var roots = new List<FieldNode>();
        var nodes = new Dictionary<string, FieldNode>(StringComparer.Ordinal);
        foreach (PdfFormDataField field in _fields) {
            string[] parts = field.Name.Split('.');
            if (parts.Length > MaxFdfFieldDepth || parts.Any(string.IsNullOrWhiteSpace)) parts = new[] { field.Name };
            List<FieldNode> siblings = roots;
            FieldNode? node = null;
            string path = string.Empty;
            foreach (string part in parts) {
                path = path.Length == 0 ? part : path + "." + part;
                if (!nodes.TryGetValue(path, out node)) {
                    nodes.Add(path, node = new FieldNode(part));
                    siblings.Add(node);
                }
                siblings = node.Children;
            }
            node!.Field = field;
        }
        return roots;
    }

    private sealed class FieldNode {
        internal FieldNode(string name) => Name = name;
        internal string Name { get; }
        internal PdfFormDataField? Field { get; set; }
        internal List<FieldNode> Children { get; } = new();
    }

    private sealed class Utf8StringWriter : StringWriter {
        public override Encoding Encoding => new UTF8Encoding(false);
    }

    /// <summary>Parses encoded XFDF using its BOM or XML declaration within the shared document limits.</summary>
    public static PdfFormDataSet ParseXfdfBytes(
        byte[] xfdf,
        int maxFields = DefaultMaxXfdfFields,
        int maxValueCharacters = DefaultMaxXfdfValueCharacters,
        int maxDocumentCharacters = DefaultMaxXfdfDocumentCharacters,
        int maxDocumentBytes = DefaultMaxXfdfDocumentBytes) {
        Guard.NotNull(xfdf, nameof(xfdf));
        var limits = new DataLimits(maxFields, maxValueCharacters, maxDocumentCharacters);
        ValidateLimits(limits);
#pragma warning disable CA1512 // ThrowIfNegativeOrZero is unavailable on every target framework.
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDocumentBytes);
#pragma warning restore CA1512
        if (xfdf.Length > maxDocumentBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, nameof(maxDocumentBytes), maxDocumentBytes, message: "XFDF document byte limit exceeded.");
        var settings = CreateXfdfReaderSettings(maxDocumentCharacters);
        using var stream = new MemoryStream(xfdf, writable: false);
        try {
            // Creating the reader already decodes the first characters, so it can reach the limit too.
            using var reader = System.Xml.XmlReader.Create(stream, settings);
            return ParseXfdfReader(reader, limits);
        } catch (System.Xml.XmlException exception) when (OfficeInvalidFile.IsXmlCharacterLimit(exception)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, nameof(maxDocumentCharacters), maxDocumentCharacters,
                message: "XFDF document character limit exceeded.", innerException: exception);
        }
    }
    /// <summary>Parses bounded, DTD-free XFDF field data.</summary>
    public static PdfFormDataSet ParseXfdf(
        string xfdf,
        int maxFields = DefaultMaxXfdfFields,
        int maxValueCharacters = DefaultMaxXfdfValueCharacters,
        int maxDocumentCharacters = DefaultMaxXfdfDocumentCharacters) {
        Guard.NotNull(xfdf, nameof(xfdf));
        return ParseXfdf(xfdf, new DataLimits(maxFields, maxValueCharacters, maxDocumentCharacters));
    }

    /// <summary>Parses XFDF under the limits of a form filler, which names its own options when one is exceeded.</summary>
    internal static PdfFormDataSet ParseXfdf(string xfdf, PdfFormFillerOptions options) {
        Guard.NotNull(xfdf, nameof(xfdf));
        return ParseXfdf(xfdf, FillerLimits(options));
    }

    private static PdfFormDataSet ParseXfdf(string xfdf, DataLimits limits) {
        ValidateLimits(limits);
        if (xfdf.Length > limits.Document) throw limits.DocumentExceeded("XFDF document character limit exceeded.");
        using var reader = System.Xml.XmlReader.Create(new StringReader(xfdf), CreateXfdfReaderSettings(limits.Document));
        return ParseXfdfReader(reader, limits);
    }

    private sealed class DataLimits(int fields, int valueCharacters, int document, string fieldsName = "maxFields",
        string valueCharactersName = "maxValueCharacters", string documentName = "maxDocumentCharacters") {
        internal int Fields { get; } = fields;
        internal int ValueCharacters { get; } = valueCharacters;
        internal int Document { get; } = document;
        internal OfficeLimitExceededException FieldsExceeded(string message) => new(OfficeLimitOwners.Pdf, fieldsName, Fields, message: message);
        internal OfficeLimitExceededException ValuesExceeded(string message) => new(OfficeLimitOwners.Pdf, valueCharactersName, ValueCharacters, message: message);
        internal OfficeLimitExceededException DocumentExceeded(string message) => new(OfficeLimitOwners.Pdf, documentName, Document, message: message);
    }

    private static DataLimits FillerLimits(PdfFormFillerOptions options) =>
        new(options.MaxXfdfFields, options.MaxXfdfValueCharacters, options.MaxXfdfDocumentCharacters,
            nameof(options.MaxXfdfFields), nameof(options.MaxXfdfValueCharacters), nameof(options.MaxXfdfDocumentCharacters));

    private static void ValidateLimits(DataLimits limits) {
#pragma warning disable CA1512 // ThrowIfNegativeOrZero is unavailable on every target framework.
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limits.Fields, "maxFields");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limits.ValueCharacters, "maxValueCharacters");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limits.Document, "maxDocument");
#pragma warning restore CA1512
    }

    private static System.Xml.XmlReaderSettings CreateXfdfReaderSettings(int maxDocumentCharacters) =>
        new() { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = maxDocumentCharacters };

    private static PdfFormDataSet ParseXfdfReader(System.Xml.XmlReader reader, DataLimits limits) {
        var document = new System.Xml.XmlDocument { XmlResolver = null };
        try {
            document.Load(OfficeXmlLimitingReader.Create(reader, "XFDF"));
        } catch (OfficeLimitExceededException exception) {
            throw exception.WithOwner(OfficeLimitOwners.Pdf);
        }
        var fields = new List<PdfFormDataField>();
        long characters = 0, nameCharacters = 0;
        int read = 0;
        foreach (System.Xml.XmlNode node in document.GetElementsByTagName("field", "*")) {
            if (++read > limits.Fields) throw limits.FieldsExceeded("XFDF field count limit exceeded.");
            string name = GetXfdfFieldName(node);
            CountName(ref nameCharacters, name.Length, limits, "XFDF");
            var values = new List<string>();
            bool hasChildFields = false;
            foreach (System.Xml.XmlNode child in node.ChildNodes) {
                if (child.LocalName == "field") hasChildFields = true;
                if (child.LocalName != "value") continue;
                string value = child.InnerText;
                characters += value.Length;
                if (characters > limits.ValueCharacters) throw limits.ValuesExceeded("XFDF value character limit exceeded.");
                values.Add(value);
            }
            if (values.Count == 0) {
                // A field that only groups others has no value of its own.
                if (hasChildFields) continue;
                values.Add(string.Empty);
            }
            fields.Add(new PdfFormDataField(name, values));
        }
        return new PdfFormDataSet(fields);
    }

    /// <summary>Limits full field names to the document size, because each nested field repeats the names of its parents.</summary>
    private static void CountName(ref long total, int added, DataLimits limits, string format) {
        total += added;
        if (total > limits.Document) throw limits.DocumentExceeded(format + " field names exceed the document size limit.");
    }

    /// <summary>Joins the name of a field with the names of the fields it is nested in.</summary>
    private static string GetXfdfFieldName(System.Xml.XmlNode field) {
        var parts = new List<string>();
        for (System.Xml.XmlNode? node = field; node is { LocalName: "field" }; node = node.ParentNode) {
            if (parts.Count == MaxFdfFieldDepth) throw new FormatException("The XFDF fields are nested too deeply.");
            parts.Add(node.Attributes?["name"]?.Value ?? throw new FormatException("XFDF field name is missing."));
        }
        parts.Reverse();
        return string.Join(".", parts);
    }
}
