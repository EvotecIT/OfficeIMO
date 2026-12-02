using System.Globalization;
using System.Text;
using System.Text.Json;
using OfficeIMO.Archives;

namespace OfficeIMO.Tool.Commands.Archive;

internal static class ArchiveCommand {
    internal const string Usage = """
          officeimo archive list <path> [--volume <path>]... [--volume-format <format>]
            [--max-zip-prefix-bytes <bytes>] [--password-env <name>]
          officeimo archive verify <path> [--volume <path>]... [--volume-format <format>]
            [--max-zip-prefix-bytes <bytes>] [--password-env <name>] [--ordinal <number>]...
          officeimo archive extract <path> --output <directory> [--volume <path>]... [--volume-format <format>]
            [--max-zip-prefix-bytes <bytes>] [--password-env <name>] [--entry <path>]...

          --volume <path>                 Add a later volume in archive order. Multi-path input defaults to RAR5.
          --volume-format <format>        Select zip, 7z, cab, rar-legacy or rar5 for the supplied paths.
          --max-zip-prefix-bytes <bytes>  Allow up to this many prepended bytes on a supported single-disk ZIP. Default is zero.
          --password-env <name>          Read the password for ZIP, 7z or RAR5 from a named environment variable.
        """;

    internal static async Task<int> RunAsync(string[] args, Stream output, TextWriter error, CancellationToken token) {
        if (args.Length == 0 || args[0] is "-h" or "--help" or "help" ||
            args.Length == 2 && (args[0] is "list" or "verify" or "extract") && (args[1] is "-h" or "--help")) {
            await output.WriteAsync(Encoding.UTF8.GetBytes(Usage + Environment.NewLine), token).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }
        try {
            Request request = Parse(args);
            token.ThrowIfCancellationRequested();
            string? password = EnvironmentVariablePassword.Read(request.PasswordEnvironmentVariable, "--password-env", allowEmpty: true);
            return request.Action == "extract" ? Extract(request, password, output, token) : Inspect(request, password, output, token);
        } catch (OperationCanceledException) when (token.IsCancellationRequested) {
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (ArgumentException failure) {
            await error.WriteLineAsync(failure.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        } catch (FileNotFoundException failure) {
            await error.WriteLineAsync(failure.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.InputNotFound;
        } catch (Exception failure) when (failure is ArchiveCorruptionException or ArchivePasswordException or InvalidDataException
            or NotSupportedException or OfficeInspectionResourceLimitException) {
            await error.WriteLineAsync(failure.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (Exception failure) when (failure is IOException or UnauthorizedAccessException) {
            await error.WriteLineAsync(failure.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OperationFailed;
        }
    }

    private static int Inspect(Request request, string? password, Stream output, CancellationToken token) {
        var options = new ArchiveInspectionOptions {
            MaxZipPrefixBytes = request.MaxZipPrefixBytes,
            ZipPassword = password,
            SevenZipPassword = password,
            Rar5Password = password
        };
        using ArchiveInspection inspection = request.VolumeFormat is { } format
            ? ArchiveInspector.OpenVolumes(format, request.Paths, options, token)
            : ArchiveInspector.Open(request.Paths[0], options, token);
        ArchiveVerificationResult? verification = request.Action == "verify"
            ? inspection.Verify(request.Ordinals.Count == 0
                ? inspection.Entries.Where(entry => inspection.Format == ArchiveFormat.Zip || !entry.IsDirectory)
                    .Select(entry => entry.Ordinal).ToArray()
                : request.Ordinals, token) : null;
        using var json = new Utf8JsonWriter(output);
        json.WriteStartObject();
        json.WriteString("format", inspection.Format.ToString());
        json.WriteNumber("inputBytes", inspection.InputLength);
        json.WriteNumber("volumeCount", inspection.VolumeCount);
        json.WriteStartArray("members");
        if (verification == null) {
            foreach (ArchiveInspectionEntry entry in inspection.Entries) {
                token.ThrowIfCancellationRequested();
                WriteMember(json, entry);
                json.WriteEndObject();
            }
        } else {
            foreach (ArchiveMemberVerification member in verification.Members) {
                token.ThrowIfCancellationRequested();
                WriteMember(json, member.Entry);
                json.WriteString("status", member.Status.ToString());
                json.WriteString("integrityChecks", member.IntegrityChecks.ToString());
                if (member.Code != null) json.WriteString("verificationCode", member.Code);
                if (member.Message != null) json.WriteString("verificationMessage", member.Message);
                if (member.ErrorOffset is long offset) json.WriteNumber("errorOffset", offset);
                json.WriteEndObject();
            }
        }
        json.WriteEndArray();
        json.WriteEndObject();
        json.Flush();
        return verification?.Members.Any(member => member.Status != ArchiveVerificationStatus.Verified) == true
            ? (int)OfficeImoToolExitCode.ValidationFailed : (int)OfficeImoToolExitCode.Success;
    }

    private static void WriteMember(Utf8JsonWriter json, ArchiveInspectionEntry entry) {
        json.WriteStartObject();
        json.WriteNumber("ordinal", entry.Ordinal);
        json.WriteString("name", entry.RawName);
        json.WriteString("kind", entry.Kind.ToString());
        json.WriteNumber("size", entry.Length);
        json.WriteBoolean("canRead", entry.CanRead);
        json.WriteString("compression", entry.Compression.ToString());
        if (entry.LinkTarget != null) json.WriteString("linkTarget", entry.LinkTarget);
        if (entry.Diagnostic != null) json.WriteString("diagnostic", entry.Diagnostic.Code);
    }

    private static int Extract(Request request, string? password, Stream output, CancellationToken token) {
        var options = new ArchiveExtractionOptions {
            IncludeFile = request.Entries.Count == 0 ? null : request.Entries.Contains,
            MaxZipPrefixBytes = request.MaxZipPrefixBytes,
            ZipPassword = password,
            SevenZipPassword = password,
            Rar5Password = password
        };
        ArchiveExtractionResult result = request.VolumeFormat is { } format
            ? ArchiveExtractor.ExtractVolumes(format, request.Paths, request.Destination!, options, token)
            : ArchiveExtractor.Extract(request.Paths[0], request.Destination!, options, token);
        using var json = new Utf8JsonWriter(output);
        json.WriteStartObject();
        json.WriteString("format", result.Format.ToString());
        json.WriteNumber("totalBytes", result.TotalBytes);
        json.WriteStartArray("files");
        foreach (ExtractedArchiveFile file in result.Files) json.WriteStringValue(file.RelativePath);
        json.WriteEndArray();
        json.WriteEndObject();
        json.Flush();
        return (int)OfficeImoToolExitCode.Success;
    }

    private static Request Parse(string[] args) {
        if (args.Length < 2 || args[0] is not ("list" or "verify" or "extract") || args[1].StartsWith("--", StringComparison.Ordinal))
            throw new ArgumentException(Usage);
        string action = args[0];
        var paths = new List<string> { args[1] };
        var ordinals = new List<int>();
        var entries = new HashSet<string>(StringComparer.Ordinal);
        string? destination = null;
        string? passwordEnvironmentVariable = null;
        ArchiveFormat? volumeFormat = null;
        int? maxZipPrefixBytes = null;
        for (int index = 2; index < args.Length; index++) {
            string key = args[index];
            if (++index >= args.Length || args[index].StartsWith("--", StringComparison.Ordinal))
                throw new ArgumentException("Missing value for " + key + ".");
            string value = args[index];
            switch (key) {
                case "--volume": paths.Add(value); break;
                case "--password-env" when passwordEnvironmentVariable == null: passwordEnvironmentVariable = value; break;
                case "--volume-format" when volumeFormat == null: volumeFormat = ParseVolumeFormat(value); break;
                case "--max-zip-prefix-bytes" when maxZipPrefixBytes == null &&
                    int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int limit):
                    maxZipPrefixBytes = limit;
                    break;
                case "--ordinal" when action == "verify" && int.TryParse(value, NumberStyles.None,
                    CultureInfo.InvariantCulture, out int ordinal): ordinals.Add(ordinal); break;
                case "--entry" when action == "extract": entries.Add(value); break;
                case "--output" when action == "extract" && destination == null: destination = value; break;
                default: throw new ArgumentException("Invalid archive option or value: " + key + ".");
            }
        }
        if (action == "extract" && string.IsNullOrWhiteSpace(destination))
            throw new ArgumentException("Archive extraction requires --output.");
        if (volumeFormat == null && paths.Count > 1) volumeFormat = ArchiveFormat.Rar5;
        return new Request(action, paths, ordinals, entries, destination, volumeFormat, maxZipPrefixBytes ?? 0, passwordEnvironmentVariable);
    }

    private static ArchiveFormat ParseVolumeFormat(string value) => value.ToLowerInvariant() switch {
        "zip" => ArchiveFormat.Zip,
        "7z" => ArchiveFormat.SevenZip,
        "cab" => ArchiveFormat.Cab,
        "rar-legacy" => ArchiveFormat.RarLegacy,
        "rar5" => ArchiveFormat.Rar5,
        _ => throw new ArgumentException("Choose zip, 7z, cab, rar-legacy or rar5 for --volume-format.")
    };

    private sealed record Request(string Action, List<string> Paths, List<int> Ordinals, HashSet<string> Entries,
        string? Destination, ArchiveFormat? VolumeFormat, int MaxZipPrefixBytes, string? PasswordEnvironmentVariable);
}
