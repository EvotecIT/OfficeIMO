using System.Text.Json.Nodes;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Toml;
using OfficeIMO.Yaml;

namespace OfficeIMO.Data.Conversions;

/// <summary>
/// Converts worksheets and workbooks to JSON, JSON Lines, YAML, TOML and XML, and the rows of JSON, YAML, TOML and XML
/// data to workbooks. A worksheet is an array of row objects read with first-row headers; a workbook with several sheets is an object of
/// such arrays, keyed by sheet name. Formulas contribute their cached values.
/// </summary>
public static partial class ExcelDataConversions {
    // ------------------------------------------------------------------ worksheets and workbooks to data

    /// <summary>Returns the worksheet's rows as a JSON array.</summary>
    public static JsonNode? ToJson(this ExcelSheet sheet, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToJson(sheet, options, out report, cancellationToken));

    /// <summary>Returns the worksheet's rows as a JSON array, with the conversion report.</summary>
    internal static JsonNode? ToJson(this ExcelSheet sheet, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToJson(Open(sheet), 1, DataFormat.Csv, options, out report, cancellationToken).Rename(ref report);

    /// <summary>Writes the worksheet's rows as JSON, or JSON Lines when the path ends in <c>.jsonl</c>.</summary>
    public static OfficeConversionReport SaveAsJson(this ExcelSheet sheet, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(sheet), 1, DataFormat.Csv, DataFormat.Json, path, options, cancellationToken));

    /// <summary>Writes the worksheet's rows as UTF-8 JSON (or JSON Lines) to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsJson(this ExcelSheet sheet, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(sheet), 1, DataFormat.Csv, DataFormat.Json, stream, options, cancellationToken));

    /// <summary>Returns the worksheet's rows as XML.</summary>
    public static XDocument ToXml(this ExcelSheet sheet, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) =>
            DataConversionPublishing.ToXml(Open(sheet), 1, DataFormat.Csv, options, out report, cancellationToken).Rename(ref report));

    /// <summary>Writes the worksheet's rows as XML.</summary>
    public static OfficeConversionReport SaveAsXml(this ExcelSheet sheet, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(sheet), 1, DataFormat.Csv, DataFormat.Xml, path, options, cancellationToken));

    /// <summary>Writes the worksheet's rows as UTF-8 XML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsXml(this ExcelSheet sheet, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(sheet), 1, DataFormat.Csv, DataFormat.Xml, stream, options, cancellationToken));

    /// <summary>
    /// Returns the workbook as JSON: an array of rows for one sheet (or <see cref="DataConversionOptions.Sheet"/>), or an
    /// object of arrays keyed by sheet name.
    /// </summary>
    public static JsonNode? ToJson(this ExcelDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToJson(document, options, out report, cancellationToken));

    /// <summary>Returns the workbook as JSON, with the conversion report.</summary>
    internal static JsonNode? ToJson(this ExcelDocument document, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        DataConversionPublishing.ToJson(Open(document, options), 1, DataFormat.Csv, options, out report, cancellationToken).Rename(ref report);

    /// <summary>Writes the workbook as JSON, or JSON Lines when the path ends in <c>.jsonl</c>.</summary>
    public static OfficeConversionReport SaveAsJson(this ExcelDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(document, options), 1, DataFormat.Csv, DataFormat.Json, path, options, cancellationToken));

    /// <summary>Writes the workbook as UTF-8 JSON (or JSON Lines) to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsJson(this ExcelDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(document, options), 1, DataFormat.Csv, DataFormat.Json, stream, options, cancellationToken));

    /// <summary>
    /// Returns the workbook as XML: the rows of one sheet (or <see cref="DataConversionOptions.Sheet"/>), or one element per
    /// sheet, the same shape <see cref="SaveAsXml(ExcelDocument, string, DataConversionOptions?, CancellationToken)"/> writes.
    /// </summary>
    public static XDocument ToXml(this ExcelDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) =>
            DataConversionPublishing.ToXml(Open(document, options), 1, DataFormat.Csv, options, out report, cancellationToken).Rename(ref report));

    /// <summary>Writes the workbook as XML.</summary>
    public static OfficeConversionReport SaveAsXml(this ExcelDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(document, options), 1, DataFormat.Csv, DataFormat.Xml, path, options, cancellationToken));

    /// <summary>Writes the workbook as UTF-8 XML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsXml(this ExcelDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(document, options), 1, DataFormat.Csv, DataFormat.Xml, stream, options, cancellationToken));

    /// <summary>Returns the worksheet's rows as a YAML sequence of mappings.</summary>
    public static YamlDocument ToYaml(this ExcelSheet sheet, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) =>
            DataConversionPublishing.ToYaml(Open(sheet), 1, DataFormat.Csv, options, out report, cancellationToken).Rename(ref report));

    /// <summary>Writes the worksheet's rows as YAML.</summary>
    public static OfficeConversionReport SaveAsYaml(this ExcelSheet sheet, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(sheet), 1, DataFormat.Csv, DataFormat.Yaml, path, options, cancellationToken));

    /// <summary>Writes the worksheet's rows as UTF-8 YAML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsYaml(this ExcelSheet sheet, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(sheet), 1, DataFormat.Csv, DataFormat.Yaml, stream, options, cancellationToken));

    /// <summary>Returns the workbook as YAML: a sequence of rows for one sheet, or a mapping of sequences keyed by sheet name.</summary>
    public static YamlDocument ToYaml(this ExcelDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) =>
            DataConversionPublishing.ToYaml(Open(document, options), 1, DataFormat.Csv, options, out report, cancellationToken).Rename(ref report));

    /// <summary>Writes the workbook as YAML.</summary>
    public static OfficeConversionReport SaveAsYaml(this ExcelDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(document, options), 1, DataFormat.Csv, DataFormat.Yaml, path, options, cancellationToken));

    /// <summary>Writes the workbook as UTF-8 YAML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsYaml(this ExcelDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(document, options), 1, DataFormat.Csv, DataFormat.Yaml, stream, options, cancellationToken));

    /// <summary>Returns the worksheet's rows as a TOML document: an array of tables under <see cref="DataConversionOptions.RootName"/>.</summary>
    public static TomlDocument ToToml(this ExcelSheet sheet, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToToml(sheet, options, out report, cancellationToken));

    /// <summary>Returns the worksheet's rows as a TOML document, with the conversion report.</summary>
    internal static TomlDocument ToToml(this ExcelSheet sheet, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken) {
        TomlDocument document = DataConversionPublishing.ToToml(Open(sheet), 1, DataFormat.Csv, options, out report, cancellationToken);
        report = Excel(report);
        return document;
    }

    /// <summary>Writes the worksheet's rows as TOML.</summary>
    public static OfficeConversionReport SaveAsToml(this ExcelSheet sheet, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(sheet), 1, DataFormat.Csv, DataFormat.Toml, path, options, cancellationToken));

    /// <summary>Writes the worksheet's rows as UTF-8 TOML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsToml(this ExcelSheet sheet, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(sheet), 1, DataFormat.Csv, DataFormat.Toml, stream, options, cancellationToken));

    /// <summary>
    /// Returns the workbook as TOML: an array of tables under <see cref="DataConversionOptions.RootName"/> for one sheet,
    /// or one array of tables per sheet, keyed by sheet name.
    /// </summary>
    public static TomlDocument ToToml(this ExcelDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToToml(document, options, out report, cancellationToken));

    /// <summary>Returns the workbook as TOML, with the conversion report.</summary>
    internal static TomlDocument ToToml(this ExcelDocument document, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken) {
        TomlDocument toml = DataConversionPublishing.ToToml(Open(document, options), 1, DataFormat.Csv, options, out report, cancellationToken);
        report = Excel(report);
        return toml;
    }

    /// <summary>Writes the workbook as TOML.</summary>
    public static OfficeConversionReport SaveAsToml(this ExcelDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(document, options), 1, DataFormat.Csv, DataFormat.Toml, path, options, cancellationToken));

    /// <summary>Writes the workbook as UTF-8 TOML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsToml(this ExcelDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Excel(DataConversionPublishing.SaveAs(Open(document, options), 1, DataFormat.Csv, DataFormat.Toml, stream, options, cancellationToken));

    // ------------------------------------------------------------------ data to workbooks

    /// <summary>Returns the rows of a JSON value as a workbook: one sheet, or one per member when every root member is an array.</summary>
    public static ExcelDocument ToExcel(this JsonNode? node, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToExcel(node, options, out report, cancellationToken));

    /// <summary>Returns the rows of a JSON value as a workbook, with the conversion report.</summary>
    internal static ExcelDocument ToExcel(this JsonNode? node, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        LoadWorkbook(stream => Write(JsonDataConversions.Open(node), 1, DataFormat.Json, stream, options, cancellationToken), out report);

    /// <summary>Writes the rows of a JSON value to a workbook of the type its extension names, such as .xlsx or .xlsb.</summary>
    public static OfficeConversionReport SaveAsExcel(this JsonNode? node, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveWorkbook(path, options, cancellationToken, stream => Write(JsonDataConversions.Open(node), 1, DataFormat.Json, stream, options, cancellationToken));

    /// <summary>Writes the rows of a JSON value as an XLSX workbook to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsExcel(this JsonNode? node, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Write(JsonDataConversions.Open(node), 1, DataFormat.Json, stream, options, cancellationToken);

    /// <summary>Returns the rows of a YAML document as a workbook. Each document of a stream is a row.</summary>
    public static ExcelDocument ToExcel(this YamlDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToExcel(document, options, out report, cancellationToken));

    /// <summary>Returns the rows of a YAML document as a workbook, with the conversion report.</summary>
    internal static ExcelDocument ToExcel(this YamlDocument document, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        LoadWorkbook(stream => Write(YamlDataConversions.Open(document), YamlDataConversions.Count(document), DataFormat.Yaml, stream, options, cancellationToken), out report);

    /// <summary>Writes the rows of a YAML document to a workbook of the type its extension names, such as .xlsx or .xlsb.</summary>
    public static OfficeConversionReport SaveAsExcel(this YamlDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveWorkbook(path, options, cancellationToken, stream => Write(YamlDataConversions.Open(document), YamlDataConversions.Count(document), DataFormat.Yaml, stream, options, cancellationToken));

    /// <summary>Writes the rows of a YAML document as an XLSX workbook to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsExcel(this YamlDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Write(YamlDataConversions.Open(document), YamlDataConversions.Count(document), DataFormat.Yaml, stream, options, cancellationToken);

    /// <summary>Returns the rows of an XML document as a workbook.</summary>
    public static ExcelDocument ToExcel(this XDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToExcel(document, options, out report, cancellationToken));

    /// <summary>Returns the rows of an XML document as a workbook, with the conversion report.</summary>
    internal static ExcelDocument ToExcel(this XDocument document, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        LoadWorkbook(stream => Write(XmlDataConversions.Open(document), 1, DataFormat.Xml, stream, options, cancellationToken), out report);

    /// <summary>Writes the rows of an XML document to a workbook of the type its extension names, such as .xlsx or .xlsb.</summary>
    public static OfficeConversionReport SaveAsExcel(this XDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveWorkbook(path, options, cancellationToken, stream => Write(XmlDataConversions.Open(document), 1, DataFormat.Xml, stream, options, cancellationToken));

    /// <summary>Writes the rows of an XML document as an XLSX workbook to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsExcel(this XDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Write(XmlDataConversions.Open(document), 1, DataFormat.Xml, stream, options, cancellationToken);

    /// <summary>Returns the rows of a TOML document as a workbook, such as the tables of an <c>[[array]]</c> chosen with <see cref="DataConversionOptions.Select"/>.</summary>
    public static ExcelDocument ToExcel(this TomlDocument document, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToExcel(document, options, out report, cancellationToken));

    /// <summary>Returns the rows of a TOML document as a workbook, with the conversion report.</summary>
    internal static ExcelDocument ToExcel(this TomlDocument document, DataConversionOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        LoadWorkbook(stream => Write(TomlDataConversions.Open(document), 1, DataFormat.Toml, stream, options, cancellationToken), out report);

    /// <summary>Writes the rows of a TOML document to a workbook of the type its extension names, such as .xlsx or .xlsb.</summary>
    public static OfficeConversionReport SaveAsExcel(this TomlDocument document, string path, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveWorkbook(path, options, cancellationToken, stream => Write(TomlDataConversions.Open(document), 1, DataFormat.Toml, stream, options, cancellationToken));

    /// <summary>Writes the rows of a TOML document as an XLSX workbook to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsExcel(this TomlDocument document, Stream stream, DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Write(TomlDataConversions.Open(document), 1, DataFormat.Toml, stream, options, cancellationToken);

    // ------------------------------------------------------------------ plumbing

    internal static DataConversionPublishing.ReaderFactory Open(ExcelSheet sheet) {
        if (sheet == null) throw new ArgumentNullException(nameof(sheet));
        return context => new TableEventReader(() => sheet.CreateDataReader(new ExcelReaderOptions { A1Range = context.Options.Range }), infer: context.Options.InferTypes ?? false, positional: false, null, context);
    }

    internal static DataConversionPublishing.ReaderFactory Open(ExcelDocument document, DataConversionOptions? options) {
        if (document == null) throw new ArgumentNullException(nameof(document));
        var reader = new ExcelReaderOptions { SheetName = options?.Sheet, A1Range = options?.Range };
        return context => new TableEventReader(() => document.CreateDataReader(reader), context.Options.InferTypes ?? false,
            positional: false, options?.Sheet == null ? SheetNames(document) : null, context);
    }

    internal static IReadOnlyList<string> SheetNames(ExcelDocument document) => document.Sheets.Select(sheet => sheet.Name).ToArray();

    /// <summary>Opens a workbook file or stream for the file routes.</summary>
    internal static OfficeConversionException RequestInvalid(string message, string target, string source = "Excel") =>
        new(message, new OfficeConversionReport(source, target, diagnostics: new[] {
            new OfficeDiagnostic(OfficeDiagnosticCodes.ConversionRequestInvalid, OfficeDiagnosticSeverity.Error, message, format: source)
        }));

    /// <summary>Writes the rows of a tree source as a workbook through the streaming writer.</summary>
    internal static OfficeConversionReport Write(DataConversionPublishing.ReaderFactory open, long? documents, DataFormat source, Stream output, DataConversionOptions? options,
        CancellationToken cancellationToken) {
        if (output == null) throw new ArgumentNullException(nameof(output));
        var context = new DataConversionContext(options, cancellationToken);
        return DataConversionEngine.Write(output, context.Options, context.CancellationToken, limited => {
            using var rows = new StructuredDataReader(open, documents, context, text: false, owned: null);
            return WriteRows(rows, limited, DataFormats.Name(source));
        });
    }

    internal static OfficeConversionReport WriteRows(StructuredDataReader rows, Stream output, string source, bool headers = true) {
        DataConversionContext context = rows.Context;
        var cells = new ExcelValueReader(rows);
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using (ExcelWorkbookWriter writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { IncludeHeaderRow = headers, LeaveOpen = true })) {
            do {
                writer.WriteTable(SheetName(rows.TableName.Length == 0 ? context.Options.Sheet ?? "Data" : rows.TableName, used), cells, context.CancellationToken);
            } while (rows.NextResult());

            context.ThrowIfLossNotAllowed(source, "Excel");
        }

        return context.CreateReport(source, "Excel");
    }

    // Excel sheet names: at most 31 characters, none of []:*?/\, unique without regard to case.
    internal static string SheetName(string name, HashSet<string> used) {
        var builder = new System.Text.StringBuilder();
        foreach (char c in name) builder.Append(c is '[' or ']' or ':' or '*' or '?' or '/' or '\\' ? '_' : c);
        string candidate = builder.Length == 0 ? "Data" : builder.ToString();
        candidate = Cut(candidate, 31);
        string unique = candidate;
        for (int i = 2; !used.Add(unique); i++) {
            string suffix = " (" + i.ToString(CultureInfo.InvariantCulture) + ")";
            unique = Cut(candidate, 31 - suffix.Length) + suffix;
        }

        return unique;
    }

    // A cut never separates a surrogate pair, which would leave an unpaired UTF-16 code unit in the name.
    private static string Cut(string value, int length) =>
        value.Length <= length ? value
            : value.Substring(0, char.IsHighSurrogate(value[length - 1]) ? length - 1 : length);

    // Rows stream into an XLSX package. Any other workbook type is encoded from that package.
    private static OfficeConversionReport SaveWorkbook(string path, DataConversionOptions? options, CancellationToken cancellationToken, Func<Stream, OfficeConversionReport> write) {
        ExcelDocument.RequireDestination(path);
        if (Path.GetExtension(path).ToLowerInvariant() is "" or ".xlsx") return DataConversionEngine.SaveToPath(path, options, write, cancellationToken);
        OfficeOutputOptions effective = options ?? new DataConversionOptions();
        return DataConversionEngine.SaveToPath(path, options, stream => {
            using ExcelDocument workbook = LoadWorkbook(write, out OfficeConversionReport report);
            byte[] bytes = OfficeConversionOutput.Encode<ExcelSaveOptions>(ref report, effective, save => workbook.EncodeForPath(path, save));
            stream.Write(bytes, 0, bytes.Length);
            return report;
        }, cancellationToken);
    }

    private static ExcelDocument LoadWorkbook(Func<Stream, OfficeConversionReport> write, out OfficeConversionReport report) {
        var buffer = new MemoryStream();
        report = write(buffer);
        buffer.Position = 0;
        return ExcelDocument.Load(buffer);
    }

    private static T Rename<T>(this T node, ref OfficeConversionReport report) {
        report = Excel(report);
        return node;
    }

    // Worksheet sources run through the table reader the CSV route uses; reports name Excel as the source.
    private static OfficeConversionReport Excel(OfficeConversionReport report) =>
        new OfficeConversionReport("Excel", report.Target, report.OutputPath, report.ItemsWritten, report.Elapsed, report.Diagnostics);
}
