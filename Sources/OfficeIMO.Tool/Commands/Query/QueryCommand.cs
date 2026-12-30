using System.Globalization;
using System.Text;
using System.Text.Json;
using OfficeIMO.Json;
using OfficeIMO.Query;
using OfficeIMO.Toml;
using OfficeIMO.Yaml;

namespace OfficeIMO.Tool.Commands.Query;

/// <summary>Runs one path query against a YAML, JSON or TOML file through the engines' <c>Query</c> methods.</summary>
internal static class QueryCommand {
    internal const string Usage = """
OfficeIMO.Tool - query YAML, JSON and TOML

Usage:
  officeimo query <file> <query> [--format text|json] [--input-format yaml|json|jsonc|json5|toml]

The same query reads all three formats:
  services[*].name                      every item's name
  ..image                               every image key at any depth
  services[?(@.port >= 8000)].name      items whose port is at least 8000
  package[?(@.name == 'serde')].version an array-of-tables entry by field
  $[?(@.kind == 'Service')].metadata    documents of a multi-document YAML stream

Options:
  --format <text|json>         text (default): one line per match, path, line:column and value.
                               json: an array of {path, line, column, kind, value}.
  --input-format <yaml|json|jsonc|json5|toml>
                               Read the file as this format instead of by extension.

Paths in the output select the same node with YamlDocument.Select or TomlDocument.Select.
Collections print as compact JSON. Positions are one-based; 0 means the node has no source position.
JSON input uses strict syntax; .jsonc files can have comments and trailing commas, and .json5 files
use JSON5. YAML results that cannot be represented faithfully in JSON produce an input error.
""";

    internal static IEnumerable<string> SupportedExtensions() => ["yaml", "yml", "json", "jsonc", "json5", "toml"];

    private enum InputFormat {
        Yaml,
        Json,
        Toml
    }

    private sealed record Match(string Path, int Line, int Column, string Kind, JsonData? Value, string? Text);

    internal static async Task<int> RunAsync(string[] args, TextWriter output, TextWriter error, CancellationToken cancellationToken = default) {
        string? file = null, query = null, format = "text", inputFormat = null;
        for (int i = 0; i < args.Length; i++) {
            string arg = args[i];
            if (arg is "--help" or "-h" or "help") {
                await output.WriteLineAsync(Usage).ConfigureAwait(false);
                return (int)OfficeImoToolExitCode.Success;
            }
            if (arg is "--format" or "--input-format") {
                if (i + 1 >= args.Length) return await UsageErrorAsync(error, arg + " needs a value.").ConfigureAwait(false);
                if (arg == "--format") format = args[++i];
                else inputFormat = args[++i];
            } else if (arg.StartsWith("--", StringComparison.Ordinal)) {
                return await UsageErrorAsync(error, "Unknown option: " + arg).ConfigureAwait(false);
            } else if (file is null) {
                file = arg;
            } else if (query is null) {
                query = arg;
            } else {
                return await UsageErrorAsync(error, "Unexpected argument: " + arg).ConfigureAwait(false);
            }
        }
        if (file is null || query is null) return await UsageErrorAsync(error, "A file and a query are required.").ConfigureAwait(false);
        if (format is not ("text" or "json")) return await UsageErrorAsync(error, "--format must be text or json.").ConfigureAwait(false);
        InputFormat kind;
        string detected = (inputFormat ?? Path.GetExtension(file).TrimStart('.')).ToLowerInvariant();
        switch (detected) {
            case "yaml": case "yml": kind = InputFormat.Yaml; break;
            case "json": case "jsonc": case "json5": kind = InputFormat.Json; break;
            case "toml": kind = InputFormat.Toml; break;
            default:
                return await UsageErrorAsync(error, inputFormat is null
                    ? "Cannot tell the format of '" + file + "'; use --input-format yaml, json, jsonc, json5 or toml."
                    : "--input-format must be yaml, json, jsonc, json5 or toml.").ConfigureAwait(false);
        }
        if (!File.Exists(file)) {
            await error.WriteLineAsync("Input was not found: " + file).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.InputNotFound;
        }

        List<Match> matches;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            bool jsonOutput = format == "json";
            matches = kind switch {
                InputFormat.Yaml => ReadYamlMatches(file, query, jsonOutput, cancellationToken),
                InputFormat.Json => await ReadJsonMatchesAsync(file, JsonSyntaxes.FromPath("." + detected), query, cancellationToken).ConfigureAwait(false),
                _ => ReadTomlMatches(file, query, jsonOutput, cancellationToken)
            };
        } catch (OperationCanceledException) {
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (Exception exception) when (exception is FormatException or DecoderFallbackException or YamlException or TomlException or IOException or UnauthorizedAccessException) {
            await error.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (ArgumentException exception) {
            // A malformed query: the message names the position; the parameter suffix means nothing on a command line.
            string message = exception.ParamName is null ? exception.Message : exception.Message.Replace(" (Parameter '" + exception.ParamName + "')", string.Empty);
            await error.WriteLineAsync(message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        }

        if (format == "json") {
            await output.WriteLineAsync(ToJson(matches)).ConfigureAwait(false);
        } else {
            foreach (Match match in matches) {
                await output.WriteLineAsync(match.Path + "\t" + match.Line.ToString(CultureInfo.InvariantCulture) + ":" +
                    match.Column.ToString(CultureInfo.InvariantCulture) + "\t" + (match.Text is null ? Compact(match.Value!) : Escape(match.Text))).ConfigureAwait(false);
            }
        }
        return (int)OfficeImoToolExitCode.Success;
    }

    private static List<Match> ReadYamlMatches(string file, string query, bool jsonOutput, CancellationToken cancellationToken) {
        using var document = YamlDocument.Load(file, cancellationToken: cancellationToken);
        return document.Query(query).Select(match => FromYaml(match, jsonOutput)).ToList();
    }

    private static async Task<List<Match>> ReadJsonMatchesAsync(string file, JsonSyntax syntax, string query, CancellationToken cancellationToken) {
        // Reject malformed UTF-8 and keep the optional byte-order mark out of source columns.
        using var source = new StreamReader(file, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true),
            detectEncodingFromByteOrderMarks: false);
        string text = await source.ReadToEndAsync(cancellationToken).ConfigureAwait(false);
        JsonData root = new JsonDataParser(text, syntax: syntax) { CancellationToken = cancellationToken }.ParseDocument();
        cancellationToken.ThrowIfCancellationRequested();
        return JsonQueryAdapter.Query(root, query).Select(FromJson).ToList();
    }

    private static List<Match> ReadTomlMatches(string file, string query, bool jsonOutput, CancellationToken cancellationToken) {
        using var document = TomlDocument.Load(file);
        cancellationToken.ThrowIfCancellationRequested();
        return document.Query(query).Select(match => FromToml(match, jsonOutput)).ToList();
    }

    private static async Task<int> UsageErrorAsync(TextWriter error, string message) {
        await error.WriteLineAsync(message).ConfigureAwait(false);
        await error.WriteLineAsync(Usage).ConfigureAwait(false);
        return (int)OfficeImoToolExitCode.Usage;
    }

    private static string ToJson(List<Match> matches) {
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer, new JsonWriterOptions { Indented = true })) {
            writer.WriteStartArray();
            foreach (Match match in matches) {
                writer.WriteStartObject();
                writer.WriteString("path", match.Path);
                writer.WriteNumber("line", match.Line);
                writer.WriteNumber("column", match.Column);
                writer.WriteString("kind", match.Kind);
                writer.WritePropertyName("value");
                WriteJsonData(writer, match.Value!);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
        }
        return Encoding.UTF8.GetString(buffer.ToArray());
    }

    private static string Compact(JsonData value) {
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer)) WriteJsonData(writer, value);
        return Encoding.UTF8.GetString(buffer.ToArray());
    }

    /// <summary>Keeps one match per line: backslashes, tabs and line breaks are escaped.</summary>
    private static string Escape(string text) => text.Replace("\\", "\\\\").Replace("\t", "\\t").Replace("\r", "\\r").Replace("\n", "\\n");

    private static Match FromYaml(YamlQueryMatch match, bool jsonOutput) {
        YamlNode node = match.Node;
        YamlNode value = node is YamlAlias alias ? alias.Target : node;
        string kind = value switch {
            YamlMapping => "mapping",
            YamlSequence => "sequence",
            YamlScalar scalar => ScalarKind(scalar),
            _ => "scalar"
        };
        string? text = value is YamlScalar textScalar && !textScalar.IsNull ? textScalar.AsString() : null;
        if (!JsonText.IsWellFormedUtf16(match.Path)) {
            throw new FormatException(FormattableString.Invariant(
                $"Cannot write the YAML query result at {node.Start.Line}:{node.Start.Column}. Its path contains an unpaired surrogate."));
        }
        if (!jsonOutput && text is not null && !JsonText.IsWellFormedUtf16(text)) {
            throw new FormatException(FormattableString.Invariant(
                $"Cannot write the YAML query result at {node.Start.Line}:{node.Start.Column}. Its value contains an unpaired surrogate."));
        }
        JsonData? data = null;
        if ((jsonOutput || text is null) && !node.TryProjectJson(out data, out JsonSchemaFinding? finding)) {
            throw new FormatException("Cannot represent YAML query result '" + match.Path + "' as JSON: " + finding);
        }
        return new Match(match.Path, node.Start.Line, node.Start.Column, kind, data, text);
    }

    private static string ScalarKind(YamlScalar scalar) => scalar.Kind switch {
        YamlScalarKind.Null => "null",
        YamlScalarKind.Boolean => "boolean",
        YamlScalarKind.Integer or YamlScalarKind.Float => "number",
        _ => "string"
    };

    private static Match FromToml(TomlQueryMatch match, bool jsonOutput) {
        TomlNode node = match.Node;
        string kind = node.Kind switch {
            TomlNodeKind.Table => "mapping",
            TomlNodeKind.Array or TomlNodeKind.TableArray => "sequence",
            TomlNodeKind.Integer or TomlNodeKind.Float => "number",
            TomlNodeKind.Boolean => "boolean",
            _ => "string"
        };
        string? text = node is TomlValue value ? System.Convert.ToString(value.Value, CultureInfo.InvariantCulture) : null;
        if (node is TomlValue { Value: bool flag }) text = flag ? "true" : "false";
        return new Match(match.Path, node.Start.Line, node.Start.Column, kind, jsonOutput || text is null ? node.ToJsonData() : null, text);
    }

    private static Match FromJson(QueryMatch<JsonData> match) {
        JsonData value = match.Node;
        string kind = value.Kind switch {
            JsonDataKind.Object => "mapping",
            JsonDataKind.Array => "sequence",
            JsonDataKind.Number => "number",
            JsonDataKind.Boolean => "boolean",
            JsonDataKind.Null => "null",
            _ => "string"
        };
        string? text = value.Kind switch {
            JsonDataKind.String => value.GetString(),
            JsonDataKind.Number => NumberText(value),
            JsonDataKind.Boolean => value.GetBoolean() ? "true" : "false",
            _ => null
        };
        return new Match(match.Path, value.Line, value.Column, kind, value, text);
    }

    private static void WriteJsonData(Utf8JsonWriter writer, JsonData value) {
        switch (value.Kind) {
            case JsonDataKind.Object:
                writer.WriteStartObject();
                foreach (KeyValuePair<string, JsonData> property in value.Properties) {
                    writer.WritePropertyName(property.Key);
                    WriteJsonData(writer, property.Value);
                }
                writer.WriteEndObject();
                break;
            case JsonDataKind.Array:
                writer.WriteStartArray();
                foreach (JsonData item in value.Items) WriteJsonData(writer, item);
                writer.WriteEndArray();
                break;
            case JsonDataKind.String:
                writer.WriteStringValue(value.GetString());
                break;
            case JsonDataKind.Boolean:
                writer.WriteBooleanValue(value.GetBoolean());
                break;
            case JsonDataKind.Number:
                writer.WriteRawValue(NumberText(value));
                break;
            case JsonDataKind.Null:
                writer.WriteNullValue();
                break;
        }
    }

    // Write the exact decimal value, including magnitudes outside the CLR numeric types.
    private static string NumberText(JsonData value) =>
        value.HasExact && value.Exact.Sign == 0 && double.IsNegative(value.GetDouble()) ? "-0" : value.ToString();
}
