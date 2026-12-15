using System.Text.Json.Nodes;

namespace OfficeIMO.Data.Conversions;

/// <summary>Shared plumbing of the public <c>To{Target}</c>/<c>SaveAs{Target}</c> methods.</summary>
internal static class DataConversionPublishing {
    public delegate DataEventReader ReaderFactory(DataConversionContext context);

    public static OfficeConversionReport Save(ReaderFactory open, long? documents, DataFormat source, DataFormat target,
        Stream output, DataConversionOptions? options,
        CancellationToken cancellationToken) {
        if (output == null) throw new ArgumentNullException(nameof(output));
        var context = new DataConversionContext(DataConversionEngine.Normalize(options, target), cancellationToken);
        return DataConversionEngine.Write(output, context.Options, context.CancellationToken, limited => {
            using DataEventReader reader = open(context);
            using DataEventWriter writer = DataConversionEngine.CreateWriter(limited, target, context, documents, source);
            return DataConversionEngine.Run(reader, writer, context, DataFormats.Name(source), DataFormats.Name(target));
        });
    }

    public static OfficeConversionReport Save(ReaderFactory open, long? documents, DataFormat source, DataFormat target,
        string path, DataConversionOptions? options, CancellationToken cancellationToken) =>
        DataConversionEngine.SaveToPath(path, options, stream => Save(open, documents, source, target, stream, options, cancellationToken), cancellationToken);

    /// <summary>Writes the rows of a model as CSV or TSV. The model is walked twice: once for the columns, once for the rows.</summary>
    public static OfficeConversionReport SaveCsv(ReaderFactory open, long? documents, DataFormat source, Stream output, DataConversionOptions? options, bool tsv,
        CancellationToken cancellationToken) {
        if (output == null) throw new ArgumentNullException(nameof(output));
        var context = new DataConversionContext(options, cancellationToken);
        return DataConversionEngine.Write(output, context.Options, context.CancellationToken, limited => {
            using var rows = new StructuredDataReader(open, documents, context, text: true, owned: null);
            return CsvTableOutput.Write(rows, limited, DataFormats.Name(source), tsv);
        });
    }

    public static OfficeConversionReport SaveCsv(ReaderFactory open, long? documents, DataFormat source, string path, DataConversionOptions? options, bool tsv,
        CancellationToken cancellationToken) =>
        DataConversionEngine.SaveToPath(path, options, stream => SaveCsv(open, documents, source, stream, options, tsv, cancellationToken), cancellationToken);

    public static OfficeIMO.Csv.CsvDocument ToCsv(ReaderFactory open, long? documents, DataFormat source, DataConversionOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        using var buffer = new MemoryStream();
        report = SaveCsv(open, documents, source, buffer, options, tsv: false, cancellationToken);
        buffer.Position = 0;
        return OfficeIMO.Csv.CsvDocument.Load(buffer);
    }

    public static OfficeIMO.Toml.TomlDocument ToToml(ReaderFactory open, long? documents, DataFormat source, DataConversionOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        using var buffer = new MemoryStream();
        report = Save(open, documents, source, DataFormat.Toml, buffer, options, cancellationToken);
        buffer.Position = 0;
        return OfficeIMO.Toml.TomlDocument.Load(buffer);
    }

    public static JsonNode? ToJson(ReaderFactory open, long? documents, DataFormat source, DataConversionOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        if (options?.JsonLines == true) {
            options = options.Clone();
            options.JsonLines = false;
        }

        using var buffer = new MemoryStream();
        report = Save(open, documents, source, DataFormat.Json, buffer, options, cancellationToken);
        buffer.Position = 0;
        return JsonNode.Parse(buffer);
    }

    public static System.Xml.Linq.XDocument ToXml(ReaderFactory open, long? documents, DataFormat source, DataConversionOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        var context = new DataConversionContext(options, cancellationToken);
        var document = new System.Xml.Linq.XDocument();
        using (System.Xml.XmlWriter xml = document.CreateWriter())
        using (DataEventReader reader = open(context))
        using (var writer = new XmlEventWriter(xml, documents, source == DataFormat.Xml, context, ownsWriter: false)) {
            report = DataConversionEngine.Run(reader, writer, context, DataFormats.Name(source), "XML");
        }

        return document;
    }

    public static OfficeIMO.Yaml.YamlDocument ToYaml(ReaderFactory open, long? documents, DataFormat source, DataConversionOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        using var buffer = new MemoryStream();
        report = Save(open, documents, source, DataFormat.Yaml, buffer, options, cancellationToken);
        buffer.Position = 0;
        return OfficeIMO.Yaml.YamlDocument.Load(buffer);
    }

    /// <summary>
    /// Writes a source to a target file, routing tables through the CSV writer. The path refines the target: <c>.jsonl</c>
    /// selects JSON Lines and <c>.tsv</c> or <c>.tab</c> selects TSV.
    /// </summary>
    public static OfficeConversionReport SaveAs(ReaderFactory open, long? documents, DataFormat source, DataFormat target, string path, DataConversionOptions? options,
        CancellationToken cancellationToken) {
        DataFormat? byPath = DataFormats.FromExtension(path);
        if (target == DataFormat.Json && byPath == DataFormat.JsonLines) target = DataFormat.JsonLines;
        if (target == DataFormat.Csv && byPath == DataFormat.Tsv) target = DataFormat.Tsv;
        return DataFormats.IsTable(target) ? SaveCsv(open, documents, source, path, options, target == DataFormat.Tsv, cancellationToken) : Save(open, documents, source, target, path, options, cancellationToken);
    }

    public static OfficeConversionReport SaveAs(ReaderFactory open, long? documents, DataFormat source, DataFormat target, Stream stream, DataConversionOptions? options,
        CancellationToken cancellationToken) =>
        DataFormats.IsTable(target) ? SaveCsv(open, documents, source, stream, options, target == DataFormat.Tsv, cancellationToken) : Save(open, documents, source, target, stream, options, cancellationToken);

    /// <summary>Serializes a JSON node to UTF-8 so it streams through the JSON reader like a file.</summary>
    public static MemoryStream Serialize(JsonNode? node) {
        var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer)) {
            if (node is null) writer.WriteNullValue();
            else node.WriteTo(writer);
        }

        buffer.Position = 0;
        return buffer;
    }
}
