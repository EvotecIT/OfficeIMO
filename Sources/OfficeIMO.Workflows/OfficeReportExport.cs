using System.Data;
using System.Globalization;
using System.Text.Json;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Workflows;

/// <summary>Summary of a completed export. No bindings or page content are returned.</summary>
public sealed record OfficeReportExportResult(string Format, int PageCount, long LengthBytes);

/// <summary>Runs a local RDL or RDLC against explicit JSON bindings. Never connects to a server.</summary>
public static class OfficeReportExport {
    /// <summary>Creates a new PDF or paginated XLSX. An existing destination is never replaced.</summary>
    public static OfficeReportExportResult Export(string definition, string bindings, string destination,
        CancellationToken cancellationToken = default) =>
        ExportAsync(definition, bindings, destination, null, cancellationToken).GetAwaiter().GetResult();

    /// <summary>Rechecks a host publication policy before staging and before committing the new file.</summary>
    public static async Task<OfficeReportExportResult> ExportAsync(string definition, string bindings, string destination,
        IOfficePublicationGuard? publicationGuard, CancellationToken cancellationToken = default) {
        var result = Prepare(definition, bindings, OutputFor(destination), cancellationToken);
        return await SaveAsync(result, destination, publicationGuard, cancellationToken).ConfigureAwait(false);
    }

    private static ReportOutputs OutputFor(string destination) =>
        Path.GetExtension(destination).ToLowerInvariant() switch {
            ".pdf" => ReportOutputs.Pdf,
            ".xlsx" => ReportOutputs.LayoutXlsx,
            _ => throw new NotSupportedException("Choose a PDF or XLSX destination.")
        };

    /// <summary>Exports the prepared snapshot shown in a preview without rereading the input files.</summary>
    public static async Task<OfficeReportExportResult> SaveAsync(ReportResult result, string destination,
        IOfficePublicationGuard? publicationGuard = null, CancellationToken cancellationToken = default) {
        string path = Path.GetFullPath(destination);
        var output = OutputFor(path);
        if (File.Exists(path)) throw new IOException("The report destination already exists.");
        async Task CheckDestination() {
            cancellationToken.ThrowIfCancellationRequested();
            if (publicationGuard != null &&
                !await publicationGuard.CanPublishAsync(path, false, cancellationToken).ConfigureAwait(false))
                throw new UnauthorizedAccessException("Report publication was denied.");
        }
        await CheckDestination().ConfigureAwait(false);
        string temporary = Path.Combine(Path.GetDirectoryName(path)!, Path.GetRandomFileName());
        bool created = false;
        try {
            long length;
            using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None)) {
                created = true;
                if (output == ReportOutputs.Pdf) result.SaveAsPdf(stream, cancellationToken: cancellationToken);
                else result.SaveAsLayoutXlsx(stream, cancellationToken: cancellationToken);
                length = stream.Length;
            }
            await CheckDestination().ConfigureAwait(false);
            File.Move(temporary, path);
            created = false;
            return new OfficeReportExportResult(output.ToString(), result.PageCount, length);
        } finally {
            if (created) File.Delete(temporary);
        }
    }

    /// <summary>Prepares one bounded snapshot for the selected outputs, including PNG previews.</summary>
    public static ReportResult Prepare(string definition, string bindings, ReportOutputs output,
        CancellationToken cancellationToken = default) {
        var token = cancellationToken;
        token.ThrowIfCancellationRequested();
        if (Path.GetExtension(definition).ToLowerInvariant() is not (".rdl" or ".rdlc") ||
            !string.Equals(Path.GetExtension(bindings), ".json", StringComparison.OrdinalIgnoreCase))
            throw new NotSupportedException("Expected an RDL or RDLC definition and JSON bindings.");
        var report = RdlReport.Load(definition, token);
        var plan = report.Compile(output);
        using var source = File.OpenRead(bindings);
        if (source.Length > 8 * 1024 * 1024) throw new InvalidDataException("Report bindings exceed 8 MiB.");
        using var json = JsonDocument.Parse(source, new JsonDocumentOptions { MaxDepth = 6 });
        var options = new ReportRunOptions { MaxPages = 250, MaxRows = 25000,
            MaxDataCells = 250000, MaxWork = 1000000 };
        using var data = new DataSet { Locale = CultureInfo.InvariantCulture };
        int rows = 0, cells = 0;
        foreach (var section in Members(json.RootElement)) {
            if (section.Name == "datasets") {
                foreach (var dataset in Members(section.Value)) {
                    var table = report.CreateDataTable(dataset.Name);
                    data.Tables.Add(table);
                    var columns = table.Columns.Cast<DataColumn>().ToDictionary(c => c.ColumnName, StringComparer.Ordinal);
                    if (dataset.Value.ValueKind != JsonValueKind.Array) throw new InvalidDataException("Expected a row array.");
                    foreach (var row in dataset.Value.EnumerateArray()) {
                        token.ThrowIfCancellationRequested();
                        if (++rows > options.MaxRows || (cells += columns.Count) > options.MaxDataCells)
                            throw new InvalidDataException("Report binding limit exceeded.");
                        var values = new object[columns.Count];
                        int count = 0;
                        foreach (var field in Members(row)) {
                            if (!columns.TryGetValue(field.Name, out var column))
                                throw new InvalidDataException("Unknown report field.");
                            values[column.Ordinal] = Value(field.Value, column.DataType) ?? DBNull.Value;
                            count++;
                        }
                        if (count != columns.Count) throw new InvalidDataException("Missing report field.");
                        table.Rows.Add(values);
                    }
                }
            } else throw new InvalidDataException("Expected datasets.");
        }
        options.SetData(data);
        return plan.Prepare(options, token).Run(token);
    }

    private static IEnumerable<JsonProperty> Members(JsonElement element) {
        if (element.ValueKind != JsonValueKind.Object) throw new InvalidDataException("Expected a JSON object.");
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (var member in element.EnumerateObject()) {
            if (!names.Add(member.Name)) throw new InvalidDataException("Duplicate report binding.");
            yield return member;
        }
    }

    private static decimal ExactDecimal(JsonElement field) {
        // Decimal parsing can round a tiny amount to zero or discard fractional cents.
        // Accept plain JSON decimals only when the parsed value round-trips exactly.
        string raw = field.GetRawText();
        if (raw.Length > 64 || raw.IndexOfAny(new[] { 'e', 'E' }) >= 0 || !field.TryGetDecimal(out decimal value))
            throw new InvalidDataException("Expected a plain decimal without an exponent.");
        if (raw.IndexOf('.') >= 0) raw = raw.TrimEnd('0').TrimEnd('.');
        if (raw == "-0") raw = "0";
        if (value.ToString("0.############################", CultureInfo.InvariantCulture) != raw)
            throw new InvalidDataException("Report number exceeds decimal precision.");
        return value;
    }

    private static object? Value(JsonElement field, Type type) => field.ValueKind switch {
        JsonValueKind.Null => null,
        JsonValueKind.True or JsonValueKind.False when type == typeof(bool) || type == typeof(object) => field.GetBoolean(),
        JsonValueKind.Number when type == typeof(int) => field.GetInt32(),
        JsonValueKind.Number when type == typeof(double) => field.GetDouble(),
        JsonValueKind.Number when type == typeof(decimal) || type == typeof(object) => ExactDecimal(field),
        JsonValueKind.String when type == typeof(DateTime) => field.GetDateTime(),
        JsonValueKind.String when type == typeof(string) || type == typeof(object) => field.GetString(),
        _ => throw new InvalidDataException("Expected a scalar value matching the report field or parameter type.")
    };
}
