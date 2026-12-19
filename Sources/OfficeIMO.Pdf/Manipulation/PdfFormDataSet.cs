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
    /// <summary>Fully qualified field name.</summary>
    public string Name { get; }
    /// <summary>Field values in source order.</summary>
    public IReadOnlyList<string> Values => Array.AsReadOnly(_values);
}

/// <summary>Dependency-free AcroForm data set with typed and XFDF interchange.</summary>
public sealed class PdfFormDataSet {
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
            foreach (PdfFormDataField field in _fields) { writer.WriteStartElement("field"); writer.WriteAttributeString("name", field.Name); foreach (string value in field.Values) writer.WriteElementString("value", value); writer.WriteEndElement(); }
            writer.WriteEndElement(); writer.WriteEndElement(); writer.WriteEndDocument();
        }
        return output.ToString();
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
        ValidateXfdfLimits(maxFields, maxValueCharacters, maxDocumentCharacters);
#pragma warning disable CA1512 // ThrowIfNegativeOrZero is unavailable on every target framework.
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDocumentBytes);
#pragma warning restore CA1512
        if (xfdf.Length > maxDocumentBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, nameof(maxDocumentBytes), maxDocumentBytes, message: "XFDF document byte limit exceeded.");
        var settings = CreateXfdfReaderSettings(maxDocumentCharacters);
        using var stream = new MemoryStream(xfdf, writable: false);
        try {
            // Creating the reader already decodes the first characters, so it can reach the limit too.
            using var reader = System.Xml.XmlReader.Create(stream, settings);
            return ParseXfdfReader(reader, new XfdfLimits(maxFields, maxValueCharacters, maxDocumentCharacters));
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
        ValidateXfdfLimits(maxFields, maxValueCharacters, maxDocumentCharacters);
        return ParseXfdf(xfdf, new XfdfLimits(maxFields, maxValueCharacters, maxDocumentCharacters));
    }

    /// <summary>Parses XFDF under the limits of a form filler, which names its own options when one is exceeded.</summary>
    internal static PdfFormDataSet ParseXfdf(string xfdf, PdfFormFillerOptions options) {
        Guard.NotNull(xfdf, nameof(xfdf));
        ValidateXfdfLimits(options.MaxXfdfFields, options.MaxXfdfValueCharacters, options.MaxXfdfDocumentCharacters);
        return ParseXfdf(xfdf, new XfdfLimits(options.MaxXfdfFields, options.MaxXfdfValueCharacters, options.MaxXfdfDocumentCharacters,
            nameof(options.MaxXfdfFields), nameof(options.MaxXfdfValueCharacters), nameof(options.MaxXfdfDocumentCharacters)));
    }

    private static PdfFormDataSet ParseXfdf(string xfdf, XfdfLimits limits) {
        if (xfdf.Length > limits.DocumentCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, limits.DocumentCharactersName, limits.DocumentCharacters, message: "XFDF document character limit exceeded.");
        using var reader = System.Xml.XmlReader.Create(new StringReader(xfdf), CreateXfdfReaderSettings(limits.DocumentCharacters));
        return ParseXfdfReader(reader, limits);
    }

    private sealed class XfdfLimits(int fields, int valueCharacters, int documentCharacters, string fieldsName = "maxFields",
        string valueCharactersName = "maxValueCharacters", string documentCharactersName = "maxDocumentCharacters") {
        internal int Fields { get; } = fields;
        internal int ValueCharacters { get; } = valueCharacters;
        internal int DocumentCharacters { get; } = documentCharacters;
        internal string FieldsName { get; } = fieldsName;
        internal string ValueCharactersName { get; } = valueCharactersName;
        internal string DocumentCharactersName { get; } = documentCharactersName;
    }

    private static void ValidateXfdfLimits(int maxFields, int maxValueCharacters, int maxDocumentCharacters) {
#pragma warning disable CA1512 // ThrowIfNegativeOrZero is unavailable on every target framework.
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxFields);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxValueCharacters);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDocumentCharacters);
#pragma warning restore CA1512
    }

    private static System.Xml.XmlReaderSettings CreateXfdfReaderSettings(int maxDocumentCharacters) =>
        new() { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = maxDocumentCharacters };

    private static PdfFormDataSet ParseXfdfReader(System.Xml.XmlReader reader, XfdfLimits limits) {
        var document = new System.Xml.XmlDocument { XmlResolver = null };
        document.Load(reader);
        var fields = new List<PdfFormDataField>(); int valueCharacters = 0;
        foreach (System.Xml.XmlNode node in document.GetElementsByTagName("field", "*")) {
            if (fields.Count >= limits.Fields) throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, limits.FieldsName, limits.Fields, message: "XFDF field count limit exceeded.");
            string? name = node.Attributes?["name"]?.Value; var values = new List<string>();
            foreach (System.Xml.XmlNode child in node.ChildNodes) {
                if (child.LocalName != "value") continue; string value = child.InnerText; valueCharacters = checked(valueCharacters + value.Length); if (valueCharacters > limits.ValueCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, limits.ValueCharactersName, limits.ValueCharacters, message: "XFDF value character limit exceeded."); values.Add(value);
            }
            if (values.Count == 0) values.Add(string.Empty); fields.Add(new PdfFormDataField(name ?? throw new FormatException("XFDF field name is missing."), values));
        }
        return new PdfFormDataSet(fields);
    }
}
