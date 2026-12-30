using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using OfficeIMO.Diff;
using OfficeIMO.Json;
using OfficeIMO.Toml;
using OfficeIMO.Workflows.Configuration;
using OfficeIMO.Yaml;

namespace OfficeIMO.Tool.Commands.Configuration;

internal static class ConfigurationCommand {
    internal const string Usage = """
OfficeIMO.Tool - Validate YAML, TOML and JSON configuration, and patch YAML and TOML

Usage:
  officeimo config validate <file> --schema <schema.json> [--format text|json]
  officeimo config patch <file> --patch <patch.json> [--merge] [--schema <schema.json>] [--write]

validate checks every YAML document or the single TOML or JSON document against a local JSON Schema.
JSON files, schemas and patches use strict syntax; .jsonc files can have comments and trailing
commas, and .json5 files use JSON5.
patch changes YAML and TOML files only, because comments in a JSON file would be lost.
patch prints a unified diff and only saves the patched document with --write.
A write fails if the input changed after the command read it.
--merge selects JSON Merge Patch. Without it, the patch is an RFC 6902 JSON Patch.
Patch pointers address the first document of a YAML stream. With --schema, all documents
in the result must validate before the command prints or writes the patch.
""";

    private const int MaximumJsonBytes = 16 * 1024 * 1024;

    internal static async Task<int> RunAsync(string[] args, TextWriter output, TextWriter error, CancellationToken cancellationToken) {
        if (args.Length == 0 || args.Any(static arg => arg is "--help" or "-h")) {
            await output.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }

        if (!TryParse(args, out Arguments? options) || options is null) {
            await error.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        }

        string extension = Path.GetExtension(options.Input).ToLowerInvariant();
        bool json = extension is ".json" or ".jsonc" or ".json5";
        if (!json && extension is not (".yaml" or ".yml" or ".toml") || json && options.Patch is not null) {
            await error.WriteLineAsync(options.Patch is null
                ? "The input file must have a .yaml, .yml, .toml, .json, .jsonc or .json5 extension."
                : "The input file to patch must have a .yaml, .yml or .toml extension.").ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        }

        try {
            cancellationToken.ThrowIfCancellationRequested();
            JsonSchema? schema = options.Schema is null ? null : OfficeConfigurationValidation.LoadSchema(options.Schema);
            string? patch = options.Patch is null ? null : await ReadPatchAsync(options.Patch, cancellationToken).ConfigureAwait(false);
            if (json) {
                JsonData data = CreateParser(options.Input, await ReadJsonAsync(options.Input, "JSON file", cancellationToken).ConfigureAwait(false), cancellationToken).ParseDocument();
                return await FinishAsync(options, [schema!.Validate(data)], null, null, null,
                    static (_, _) => Task.CompletedTask, output, error, cancellationToken).ConfigureAwait(false);
            }

            if (extension == ".toml") {
                TomlLoadOptions loadOptions = TomlLoadOptions.UntrustedDefaults;
                ConfigurationInputSnapshot? snapshot = options.Write
                    ? await ConfigurationInputSnapshot.CaptureAsync(options.Input, loadOptions.MaxInputBytes, cancellationToken).ConfigureAwait(false)
                    : null;
                using Stream source = snapshot?.OpenRead() ?? File.OpenRead(options.Input);
                using TomlDocument document = await TomlDocument.LoadAsync(source, loadOptions, cancellationToken).ConfigureAwait(false);
                return await RunDocumentAsync(document, options, schema, patch, snapshot, output, error, cancellationToken).ConfigureAwait(false);
            }

            YamlLoadOptions yamlOptions = YamlLoadOptions.UntrustedDefaults;
            yamlOptions.DuplicateKeys = YamlDuplicateKeyPolicy.Error;
            ConfigurationInputSnapshot? yamlSnapshot = options.Write
                ? await ConfigurationInputSnapshot.CaptureAsync(options.Input, yamlOptions.MaxInputBytes, cancellationToken).ConfigureAwait(false)
                : null;
            using Stream yamlSource = yamlSnapshot?.OpenRead() ?? File.OpenRead(options.Input);
            using YamlDocument yaml = await YamlDocument.LoadAsync(yamlSource, yamlOptions, cancellationToken).ConfigureAwait(false);
            return await RunDocumentAsync(yaml, options, schema, patch, yamlSnapshot, output, error, cancellationToken).ConfigureAwait(false);
        } catch (OperationCanceledException) {
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (Exception exception) when (exception is FileNotFoundException or DirectoryNotFoundException) {
            await error.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.InputNotFound;
        } catch (Exception exception) when (exception is OfficePatchException or OfficePatchException) {
            await error.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OperationFailed;
        } catch (Exception exception) when (exception is YamlException or TomlException or
                OfficeLimitExceededException { Owner: OfficeLimitOwners.Yaml or OfficeLimitOwners.Toml } or JsonSchemaException
            or FormatException or InvalidDataException or IOException or UnauthorizedAccessException or DecoderFallbackException) {
            await error.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        }
    }

    private static async Task<int> RunDocumentAsync(
        YamlDocument document, Arguments options, JsonSchema? schema, string? patch, ConfigurationInputSnapshot? snapshot,
        TextWriter output, TextWriter error,
        CancellationToken cancellationToken) {
        string? before = patch is null ? null : document.ToString();
        if (patch is not null) {
            if (options.Merge) document.ApplyMergePatch(patch);
            else document.ApplyJsonPatch(patch);
        }

        return await FinishAsync(options, schema is null ? null : OfficeConfigurationValidation.Validate(document, schema, cancellationToken),
            before, patch is null ? null : document.ToString(), snapshot, (destination, token) => document.SaveAsync(destination, cancellationToken: token),
            output, error, cancellationToken).ConfigureAwait(false);
    }

    private static async Task<int> RunDocumentAsync(
        TomlDocument document, Arguments options, JsonSchema? schema, string? patch, ConfigurationInputSnapshot? snapshot,
        TextWriter output, TextWriter error,
        CancellationToken cancellationToken) {
        string? before = patch is null ? null : document.ToString();
        if (patch is not null) {
            if (options.Merge) document.ApplyMergePatch(patch);
            else document.ApplyJsonPatch(patch);
        }

        return await FinishAsync(options, schema is null ? null : OfficeConfigurationValidation.Validate(document, schema, cancellationToken),
            before, patch is null ? null : document.ToString(), snapshot, (destination, token) => document.SaveAsync(destination, cancellationToken: token),
            output, error, cancellationToken).ConfigureAwait(false);
    }

    private static async Task<int> FinishAsync(
        Arguments options, IReadOnlyList<JsonSchemaValidationResult>? results, string? before, string? after,
        ConfigurationInputSnapshot? snapshot, Func<Stream, CancellationToken, Task> save, TextWriter output, TextWriter error,
        CancellationToken cancellationToken) {
        if (results is not null) {
            bool valid = results.All(static result => result.IsValid);
            if (options.Patch is null || !valid) {
                await WriteValidationAsync(options, results, valid, options.Patch is null ? output : error).ConfigureAwait(false);
            }
            if (!valid) return (int)OfficeImoToolExitCode.ValidationFailed;
        }

        if (options.Patch is null || string.Equals(before, after, StringComparison.Ordinal)) {
            return (int)OfficeImoToolExitCode.Success;
        }

        string diff = OfficeUnifiedDiff.Create(before, after, cancellationToken: cancellationToken);
        if (snapshot is not null) {
            try {
                await snapshot.SaveAsync(save, cancellationToken).ConfigureAwait(false);
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
                await error.WriteLineAsync(exception.Message).ConfigureAwait(false);
                return (int)OfficeImoToolExitCode.OutputFailed;
            }
        }

        await output.WriteAsync(diff).ConfigureAwait(false);
        return (int)OfficeImoToolExitCode.Success;
    }

    private static async Task WriteValidationAsync(Arguments options, IReadOnlyList<JsonSchemaValidationResult> results, bool valid, TextWriter output) {
        if (options.Json) {
            var bytes = new System.Buffers.ArrayBufferWriter<byte>();
            using (var json = new Utf8JsonWriter(bytes)) {
                json.WriteStartObject();
                json.WriteString("schema", "officeimo.config.validation.v1");
                json.WriteString("path", options.Input);
                json.WriteBoolean("isValid", valid);
                json.WriteStartArray("documents");
                for (int i = 0; i < results.Count; i++) {
                    JsonSchemaValidationResult result = results[i];
                    json.WriteStartObject();
                    json.WriteNumber("document", i + 1);
                    json.WriteBoolean("isValid", result.IsValid);
                    json.WriteBoolean("isTruncated", result.IsTruncated);
                    json.WriteStartArray("uncheckedFormats");
                    foreach (string format in result.UncheckedFormats) json.WriteStringValue(format);
                    json.WriteEndArray();
                    json.WriteStartArray("findings");
                    foreach (JsonSchemaFinding finding in result.Findings) {
                        json.WriteStartObject();
                        json.WriteString("keyword", finding.Keyword);
                        json.WriteString("instancePath", finding.InstancePath);
                        json.WriteString("schemaPath", finding.SchemaPath);
                        json.WriteString("message", finding.Message);
                        json.WriteNumber("line", finding.Line);
                        json.WriteNumber("column", finding.Column);
                        json.WriteEndObject();
                    }
                    json.WriteEndArray();
                    json.WriteEndObject();
                }
                json.WriteEndArray();
                json.WriteEndObject();
            }
            await output.WriteLineAsync(Encoding.UTF8.GetString(bytes.WrittenSpan)).ConfigureAwait(false);
            return;
        }

        for (int i = 0; i < results.Count; i++) {
            foreach (JsonSchemaFinding finding in results[i].Findings) {
                await output.WriteLineAsync(FormattableString.Invariant(
                    $"{options.Input}:{finding.Line}:{finding.Column}: document {i + 1} {finding.InstancePath} {finding.Message} ({finding.Keyword})")).ConfigureAwait(false);
            }
        }
        if (valid) await output.WriteLineAsync(FormattableString.Invariant($"{options.Input}: {results.Count} document(s) valid.")).ConfigureAwait(false);
    }

    private static async Task<string> ReadPatchAsync(string path, CancellationToken cancellationToken) {
        string patch = await ReadJsonAsync(path, "JSON patch", cancellationToken).ConfigureAwait(false);
        if (JsonSyntaxes.FromPath(path) != JsonSyntax.Strict) {
            string json = CreateParser(path, patch, cancellationToken).RewriteAsJson();
            // YAML reads the patch too, and there these characters are only allowed escaped.
            return Regex.Replace(json, "[\u007F-\u009F\uFFFE\uFFFF]", static match => "\\u" + ((int)match.Value[0]).ToString("X4", CultureInfo.InvariantCulture));
        }

        // The document reads the text itself: a number keeps its form, and a repeated name is an error there.
        _ = JsonData.Parse(patch);
        return patch;
    }

    private static JsonDataParser CreateParser(string path, string text, CancellationToken cancellationToken) =>
        new(text, rejectDuplicateNames: true, JsonSyntaxes.FromPath(path)) { CancellationToken = cancellationToken };

    private static async Task<string> ReadJsonAsync(string path, string name, CancellationToken cancellationToken) {
        await using FileStream stream = File.OpenRead(path);
        if (stream.Length > MaximumJsonBytes) throw new InvalidDataException($"The {name} exceeds the 16 MiB input limit.");

        using var reader = new StreamReader(stream, new UTF8Encoding(false, true), detectEncodingFromByteOrderMarks: true);
        return await reader.ReadToEndAsync(cancellationToken).ConfigureAwait(false);
    }

    private static bool TryParse(string[] args, out Arguments? options) {
        options = null;
        if (args.Length < 2 || args[0] is not ("validate" or "patch") || args[1].StartsWith("--", StringComparison.Ordinal)) return false;

        bool patch = args[0] == "patch";
        var parsed = new Arguments(args[1]);
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (int i = 2; i < args.Length; i++) {
            string flag = args[i];
            if (!seen.Add(flag)) return false;
            switch (flag) {
                case "--schema" when HasValue(args, i):
                    parsed.Schema = args[++i];
                    break;
                case "--patch" when patch && HasValue(args, i):
                    parsed.Patch = args[++i];
                    break;
                case "--merge" when patch:
                    parsed.Merge = true;
                    break;
                case "--write" when patch:
                    parsed.Write = true;
                    break;
                case "--format" when !patch && HasValue(args, i):
                    string format = args[++i];
                    if (format is not ("text" or "json")) return false;
                    parsed.Json = format == "json";
                    break;
                default:
                    return false;
            }
        }

        if (patch ? parsed.Patch is null : parsed.Schema is null) return false;
        options = parsed;
        return true;
    }

    private static bool HasValue(string[] args, int index) =>
        index + 1 < args.Length && !string.IsNullOrEmpty(args[index + 1]) && !args[index + 1].StartsWith("--", StringComparison.Ordinal);

    private sealed class Arguments(string input) {
        public string Input { get; } = input;
        public string? Schema { get; set; }
        public string? Patch { get; set; }
        public bool Merge { get; set; }
        public bool Write { get; set; }
        public bool Json { get; set; }
    }
}
