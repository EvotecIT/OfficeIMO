using OfficeIMO.Core.Internal;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using OfficeIMO.Csv;
using OfficeIMO.Toml;
using OfficeIMO.Yaml;

namespace OfficeIMO.Data.Conversions;

/// <summary>
/// Converts a <see cref="CsvDocument"/>, including one loaded with the TSV profile, to JSON, JSON Lines, XML, YAML and
/// TOML: an array of row objects. Column types are inferred from canonical spellings only (<c>007</c> stays text), and
/// path headers (<c>address.city</c>, <c>tags[0]</c>) rebuild nested data.
/// </summary>
public static class CsvDataConversions {
    /// <summary>Returns the rows as a JSON array.</summary>
    public static JsonNode? ToJson(this CsvDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToJson(document, options, out report, cancellationToken));

    /// <summary>Returns the rows as a JSON array, with the conversion report.</summary>
    internal static JsonNode? ToJson(this CsvDocument document, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToJson(Open(document), 1, DataFormat.Csv, options, out report, cancellationToken);

    /// <summary>Writes the rows as JSON, or as JSON Lines when the path ends in <c>.jsonl</c> or <see cref="DataConversionOptions.JsonLines"/> is set.</summary>
    public static OfficeConversionReport SaveAsJson(this CsvDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(document), 1, DataFormat.Csv, DataFormat.Json, path, options, cancellationToken);

    /// <summary>Writes the rows as UTF-8 JSON (or JSON Lines) to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsJson(this CsvDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(document), 1, DataFormat.Csv, DataFormat.Json, stream, options, cancellationToken);

    /// <summary>Returns the rows as XML.</summary>
    public static XDocument ToXml(this CsvDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToXml(document, options, out report, cancellationToken));

    /// <summary>Returns the rows as XML, with the conversion report.</summary>
    internal static XDocument ToXml(this CsvDocument document, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToXml(Open(document), 1, DataFormat.Csv, options, out report, cancellationToken);

    /// <summary>Writes the rows as XML.</summary>
    public static OfficeConversionReport SaveAsXml(this CsvDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(document), 1, DataFormat.Csv, DataFormat.Xml, path, options, cancellationToken);

    /// <summary>Writes the rows as UTF-8 XML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsXml(this CsvDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(document), 1, DataFormat.Csv, DataFormat.Xml, stream, options, cancellationToken);

    /// <summary>Returns the rows as a YAML document. Strings that a YAML 1.1 reader could take for another type are quoted.</summary>
    public static YamlDocument ToYaml(this CsvDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToYaml(document, options, out report, cancellationToken));

    /// <summary>Returns the rows as a YAML document, with the conversion report.</summary>
    internal static YamlDocument ToYaml(this CsvDocument document, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToYaml(Open(document), 1, DataFormat.Csv, options, out report, cancellationToken);

    /// <summary>Writes the rows as YAML.</summary>
    public static OfficeConversionReport SaveAsYaml(this CsvDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(document), 1, DataFormat.Csv, DataFormat.Yaml, path, options, cancellationToken);

    /// <summary>Writes the rows as UTF-8 YAML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsYaml(this CsvDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(document), 1, DataFormat.Csv, DataFormat.Yaml, stream, options, cancellationToken);

    /// <summary>Returns the rows (wrapped as an array of tables) as a TOML document. Nulls are omitted and a root that is not an object is wrapped in <see cref="DataConversionOptions.RootName"/>; both are reported.</summary>
    public static TomlDocument ToToml(this CsvDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToToml(document, options, out report, cancellationToken));

    /// <summary>Returns the rows (wrapped as an array of tables) as a TOML document, with the conversion report.</summary>
    internal static TomlDocument ToToml(this CsvDocument document, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToToml(Open(document), 1, DataFormat.Csv, options, out report, cancellationToken);

    /// <summary>Writes the rows (wrapped as an array of tables) as TOML.</summary>
    public static OfficeConversionReport SaveAsToml(this CsvDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(document), 1, DataFormat.Csv, DataFormat.Toml, path, options, cancellationToken);

    /// <summary>Writes the rows (wrapped as an array of tables) as UTF-8 TOML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsToml(this CsvDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.SaveAs(Open(document), 1, DataFormat.Csv, DataFormat.Toml, stream, options, cancellationToken);

    internal static DataConversionPublishing.ReaderFactory Open(CsvDocument document) {
        if (document == null) throw new ArgumentNullException(nameof(document));
        return context => {
            if (document.InMemoryRows != null) context.ReportSkippedRows(document.ParseErrors);
            return new TableEventReader(() => document.CreateDataReader(cancellationToken: context.CancellationToken),
                context.Options.InferTypes ?? true, positional: false, null, context);
        };
    }
}
