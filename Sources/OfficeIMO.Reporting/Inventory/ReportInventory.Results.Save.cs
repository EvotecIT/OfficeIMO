using System.Net;
using OfficeIMO.Core.Internal;
using OfficeIMO.Json;
using OfficeIMO.Reporting.Data;

namespace OfficeIMO.Reporting;

public sealed partial class ReportInventory {
    /// <summary>Writes the inventory and duplicate groups as UTF-8 JSON and replaces an existing file only on success.</summary>
    public OfficeConversionReport SaveAsJson(string path, CancellationToken cancellationToken = default) =>
        Save(path, "JSON", WriteJson, cancellationToken);

    /// <summary>Writes the inventory and duplicate groups as UTF-8 JSON to a caller-owned stream, which stays open.</summary>
    public OfficeConversionReport SaveAsJson(Stream stream, CancellationToken cancellationToken = default) =>
        Save(stream, "JSON", WriteJson, cancellationToken);

    /// <summary>Asynchronously writes the inventory as UTF-8 JSON and replaces an existing file only on success.</summary>
    public Task<OfficeConversionReport> SaveAsJsonAsync(string path, CancellationToken cancellationToken = default) =>
        Task.Run(() => SaveAsJson(path, cancellationToken), cancellationToken);

    /// <summary>Asynchronously writes the inventory as UTF-8 JSON to a caller-owned stream, which stays open.</summary>
    public Task<OfficeConversionReport> SaveAsJsonAsync(Stream stream, CancellationToken cancellationToken = default) =>
        Task.Run(() => SaveAsJson(stream, cancellationToken), cancellationToken);

    /// <summary>Writes a standalone UTF-8 HTML inventory and replaces an existing file only on success.</summary>
    public OfficeConversionReport SaveAsHtml(string path, CancellationToken cancellationToken = default) =>
        Save(path, "HTML", WriteHtml, cancellationToken);

    /// <summary>Writes a standalone UTF-8 HTML inventory to a caller-owned stream, which stays open.</summary>
    public OfficeConversionReport SaveAsHtml(Stream stream, CancellationToken cancellationToken = default) =>
        Save(stream, "HTML", WriteHtml, cancellationToken);

    /// <summary>Asynchronously writes a standalone UTF-8 HTML inventory and replaces an existing file only on success.</summary>
    public Task<OfficeConversionReport> SaveAsHtmlAsync(string path, CancellationToken cancellationToken = default) =>
        Task.Run(() => SaveAsHtml(path, cancellationToken), cancellationToken);

    /// <summary>Asynchronously writes a standalone UTF-8 HTML inventory to a caller-owned stream, which stays open.</summary>
    public Task<OfficeConversionReport> SaveAsHtmlAsync(Stream stream, CancellationToken cancellationToken = default) =>
        Task.Run(() => SaveAsHtml(stream, cancellationToken), cancellationToken);

    private OfficeConversionReport Save(string path, string target, Action<Stream, CancellationToken> write, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        var timer = System.Diagnostics.Stopwatch.StartNew();
        OfficeFileCommit.WriteAtomically(destination, stream => write(stream, token), token);
        return new OfficeConversionReport("Report inventory", target, destination, Entries.Count, timer.Elapsed);
    }

    private OfficeConversionReport Save(Stream stream, string target, Action<Stream, CancellationToken> write, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(stream);
        var timer = System.Diagnostics.Stopwatch.StartNew();
        OfficeStreamWriter.Write(stream, output => write(output, token), token);
        return new OfficeConversionReport("Report inventory", target, null, Entries.Count, timer.Elapsed);
    }

    private void WriteJson(Stream destination, CancellationToken token) {
        using var output = new StreamWriter(destination, ReportDataValue.Utf8, 4096, leaveOpen: true);
        output.Write("{\"schemaVersion\":0,\"featureTotals\":");
        output.Write(JsonData.CreateObject(FeatureTotals.Select(item => Pair(item.Key, JsonData.CreateNumber(item.Value)))).ToString());
        output.Write(",\"blockerTotals\":");
        output.Write(JsonData.CreateObject(BlockerTotals.Select(item => Pair(item.Key, JsonData.CreateNumber(item.Value)))).ToString());
        output.Write(",\"externalDataBindingCount\":");
        output.Write(JsonData.CreateNumber(ExternalDataBindingCount).ToString());
        output.Write(",\"unknownDataBindingCount\":");
        output.Write(JsonData.CreateNumber(UnknownDataBindingCount).ToString());
        output.Write(",\"identicalSources\":");
        output.Write(JsonData.CreateObject(IdenticalSources.Select(item => Pair(item.Key, Strings(item.Value)))).ToString());
        output.Write(",\"identicalDefinitions\":");
        output.Write(JsonData.CreateObject(IdenticalDefinitions.Select(item => Pair(item.Key, Strings(item.Value)))).ToString());
        output.Write(",\"reports\":[");
        for (int index = 0; index < Entries.Count; index++) {
            token.ThrowIfCancellationRequested();
            if (index != 0) output.Write(',');
            output.Write(Describe(Entries[index]).ToString());
        }
        output.Write("]}");
        token.ThrowIfCancellationRequested();
    }

    private static JsonData Describe(ReportInventoryEntry entry) => Object(
        ("path", Text(entry.RelativePath)), ("format", Text(entry.Format)), ("profile", Text(entry.Profile)),
        ("sourceSha256", Text(entry.SourceSha256)), ("definitionFingerprint", Text(entry.DefinitionFingerprint)),
        ("fingerprintMethod", Text(entry.FingerprintMethod)), ("datasets", Strings(entry.DatasetNames)),
        ("features", JsonData.CreateObject(entry.Features.Select(item => Pair(item.Key, JsonData.CreateNumber(item.Value))))),
        ("parameters", JsonData.CreateArray(entry.Parameters.Select(parameter =>
            Object(("name", Text(parameter.Name)), ("type", Text(parameter.ValueType?.FullName)))))),
        ("declaredSavedRows", entry.DeclaredSavedRows is int rows ? JsonData.CreateNumber(rows) : JsonData.CreateNull()),
        ("savedDataFinding", entry.SavedDataFinding is { } savedData ? Describe(savedData) : JsonData.CreateNull()),
        ("encrypted", entry.IsEncrypted is bool encrypted ? JsonData.CreateBoolean(encrypted) : JsonData.CreateNull()),
        ("externalDataBinding", entry.HasExternalDataBinding is bool connected ? JsonData.CreateBoolean(connected) : JsonData.CreateNull()),
        ("finding", entry.Finding is { } finding ? Describe(finding) : JsonData.CreateNull()),
        ("readiness", JsonData.CreateObject(entry.Readiness.Select(item => Pair(item.Key.ToString(), Describe(item.Value))))));

    private static JsonData Describe(ReportInventoryFinding finding) =>
        Object(("status", Text(finding.Status.ToString())), ("code", Text(finding.Code)));

    private void WriteHtml(Stream destination, CancellationToken token) {
        using var output = new StreamWriter(destination, ReportDataValue.Utf8, 4096, leaveOpen: true);
        output.Write("""
            <!doctype html>
            <html lang="en"><head><meta charset="utf-8"><title>Report inventory</title>
            <style>body{font:1rem system-ui,sans-serif;margin:2rem;color:#172135}table{border-collapse:collapse;width:100%}
            th,td{border:1px solid #bec6d2;padding:.65rem;text-align:left;vertical-align:top}
            th{background:#edf1f6}ul{padding-left:1.2rem;margin:.2rem 0}code{overflow-wrap:anywhere}</style></head>
            <body><main><h1>Report inventory</h1>
            """);
        output.Write(FormattableString.Invariant($"<p>{Entries.Count} reports. An output is listed as Approximate when it can be saved with reported differences.</p>"));
        output.Write(FormattableString.Invariant($"<p>External data binding identified for {ExternalDataBindingCount} reports. Unknown data binding for {UnknownDataBindingCount} reports.</p>"));
        WriteGroup("Identical source files", IdenticalSources);
        WriteGroup("Matching definition fingerprints", IdenticalDefinitions);
        if (FeatureTotals.Count != 0) {
            output.Write("<h2>Feature totals</h2>");
            List(FeatureTotals.Select(feature => FormattableString.Invariant($"{feature.Key} ({feature.Value})")));
        }
        if (BlockerTotals.Count != 0) {
            output.Write("<h2>Blockers</h2>");
            List(BlockerTotals.Select(blocker => FormattableString.Invariant($"{blocker.Key} ({blocker.Value})")));
        }

        output.Write("<table><caption>Inspected reports</caption><thead><tr>");
        foreach (string heading in new[] { "File", "Format", "Data", "Features", "Output readiness" }) {
            output.Write("<th scope=\"col\">");
            Encode(heading);
            output.Write("</th>");
        }
        output.Write("</tr></thead><tbody>");
        foreach (var entry in Entries) {
            token.ThrowIfCancellationRequested();
            output.Write("<tr><th scope=\"row\">");
            Encode(entry.RelativePath);
            output.Write("</th><td>");
            List(new[] { entry.Format, entry.Profile, entry.SourceSha256, entry.FingerprintMethod, entry.DefinitionFingerprint }
                .OfType<string>());
            output.Write("</td><td>");
            var data = entry.DatasetNames.Select(name => "Dataset " + name).Concat(entry.Parameters.Select(parameter =>
                parameter.ValueType is { } type ? $"Parameter {parameter.Name} ({type.Name})" : $"Parameter {parameter.Name}"));
            if (entry.DeclaredSavedRows is int rows) data = data.Append(FormattableString.Invariant($"{rows} declared saved records"));
            if (entry.SavedDataFinding is { } savedData) data = data.Append($"Saved data {savedData.Status} ({savedData.Code})");
            if (entry.HasExternalDataBinding is bool external) data = data.Append(external ? "External data binding" : "No external data binding identified");
            List(data);
            output.Write("</td><td>");
            List(entry.Features.Select(item => FormattableString.Invariant($"{item.Key} ({item.Value})")));
            output.Write("</td><td>");
            List(entry.Readiness.GroupBy(item => item.Value).Select(group => $"{group.Key.Status} ({group.Key.Code}) " +
                string.Join(", ", group.Select(item => item.Key))));
            output.Write("</td></tr>");
        }
        output.Write("</tbody></table></main></body></html>");
        token.ThrowIfCancellationRequested();

        void WriteGroup(string title, IReadOnlyDictionary<string, IReadOnlyList<string>> duplicates) {
            if (duplicates.Count == 0) return;
            output.Write("<h2>");
            Encode(title);
            output.Write("</h2>");
            List(duplicates.Values.Select(paths => string.Join(", ", paths)));
        }

        void List(IEnumerable<string> items) {
            output.Write("<ul>");
            foreach (string value in items) {
                token.ThrowIfCancellationRequested();
                output.Write("<li>");
                Encode(value);
                output.Write("</li>");
            }
            output.Write("</ul>");
        }

        void Encode(string text) => output.Write(WebUtility.HtmlEncode(text));
    }

    private static JsonData Object(params (string Name, JsonData Value)[] values) =>
        JsonData.CreateObject(values.Select(item => Pair(item.Name, item.Value)));

    private static KeyValuePair<string, JsonData> Pair(string name, JsonData value) => new(name, value);

    private static JsonData Strings(IEnumerable<string> values) => JsonData.CreateArray(values.Select(Text));

    private static JsonData Text(string? value) => value is null ? JsonData.CreateNull() : JsonData.CreateString(value);
}
