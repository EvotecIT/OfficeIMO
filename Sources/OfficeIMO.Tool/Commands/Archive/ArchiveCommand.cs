using System.Globalization;
using System.Text;
using System.Text.Json;
using OfficeIMO.Archives;

namespace OfficeIMO.Tool.Commands.Archive;

internal static class ArchiveCommand {
    internal const string Usage = """
          officeimo archive list <path> [--volume <path>]...
            [--max-zip-prefix-bytes <bytes>] [--password-env <name>]
          officeimo archive verify <path> [--volume <path>]...
            [--max-zip-prefix-bytes <bytes>] [--password-env <name>] [--ordinal <number>]...
          officeimo archive extract <path> --output-directory <directory> [--volume <path>]...
            [--max-zip-prefix-bytes <bytes>] [--password-env <name>] [--entry <path>]...
            [--unsupported-members <fail|skip|rename>]

          --volume <path>                 Add a later volume in archive order. The format is detected from the first volume.
          --max-zip-prefix-bytes <bytes>  Allow up to this many prepended bytes on a supported single-disk ZIP. Default is zero.
          --password-env <name>          Read the password for ZIP, 7z or RAR5 from a named environment variable.
          --unsupported-members <policy> How to extract repeated names, names this platform does not allow and device records. Default is fail.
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
        } catch (Exception failure) when (failure is OfficeInvalidFileException or OfficePasswordException or InvalidDataException
            or NotSupportedException or OfficeLimitExceededException) {
            await error.WriteLineAsync(failure.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (Exception failure) when (failure is IOException or UnauthorizedAccessException) {
            await error.WriteLineAsync(failure.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OperationFailed;
        }
    }

    private static int Inspect(Request request, string? password, Stream output, CancellationToken token) {
        var options = new ArchiveReaderOptions {
            MaxZipPrefixBytes = request.MaxZipPrefixBytes,
            Password = password
        };
        using ArchiveReader inspection = request.Paths.Count > 1
            ? ArchiveReader.Open(request.Paths, options, token)
            : ArchiveReader.Open(request.Paths[0], options, token);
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
            foreach (ArchiveEntry entry in inspection.Entries) {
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

    private static void WriteMember(Utf8JsonWriter json, ArchiveEntry entry) {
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
            Password = password,
            UnsupportedMembers = request.UnsupportedMembers
        };
        ArchiveExtractionResult result = request.Paths.Count > 1
            ? ArchiveReader.Extract(request.Paths, request.Destination!, options, token)
            : ArchiveReader.Extract(request.Paths[0], request.Destination!, options, token);
        using var json = new Utf8JsonWriter(output);
        json.WriteStartObject();
        json.WriteString("format", result.Format.ToString());
        json.WriteNumber("totalBytes", result.TotalBytes);
        json.WriteStartArray("files");
        foreach (ExtractedArchiveFile file in result.Files) json.WriteStringValue(file.RelativePath);
        json.WriteEndArray();
        if (result.AdjustedMembers.Count != 0) {
            json.WriteStartArray("adjustedMembers");
            foreach (ArchiveExtractionAdjustment member in result.AdjustedMembers) {
                json.WriteStartObject();
                json.WriteString("name", member.Name);
                json.WriteString("path", member.RelativePath);
                json.WriteString("reason", member.Reason);
                json.WriteEndObject();
            }
            json.WriteEndArray();
        }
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
        int? maxZipPrefixBytes = null;
        ArchiveUnsupportedMember? unsupportedMembers = null;
        for (int index = 2; index < args.Length; index++) {
            string key = args[index];
            if (++index >= args.Length || args[index].StartsWith("--", StringComparison.Ordinal))
                throw new ArgumentException("Missing value for " + key + ".");
            string value = args[index];
            switch (key) {
                case "--volume": paths.Add(value); break;
                case "--password-env" when passwordEnvironmentVariable == null: passwordEnvironmentVariable = value; break;
                case "--max-zip-prefix-bytes" when maxZipPrefixBytes == null &&
                    int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int limit):
                    maxZipPrefixBytes = limit;
                    break;
                case "--ordinal" when action == "verify" && int.TryParse(value, NumberStyles.None,
                    CultureInfo.InvariantCulture, out int ordinal): ordinals.Add(ordinal); break;
                case "--entry" when action == "extract": entries.Add(value); break;
                case "--unsupported-members" when action == "extract" && unsupportedMembers == null:
                    unsupportedMembers = value switch {
                        "fail" => ArchiveUnsupportedMember.Fail,
                        "skip" => ArchiveUnsupportedMember.Skip,
                        "rename" => ArchiveUnsupportedMember.Rename,
                        _ => throw new ArgumentException("--unsupported-members must be fail, skip or rename.")
                    };
                    break;
                case "--output-directory" when action == "extract" && destination == null: destination = value; break;
                default: throw new ArgumentException("Invalid archive option or value: " + key + ".");
            }
        }
        if (action == "extract" && string.IsNullOrWhiteSpace(destination))
            throw new ArgumentException("Archive extraction requires --output-directory.");
        return new Request(action, paths, ordinals, entries, destination, maxZipPrefixBytes ?? 0, passwordEnvironmentVariable,
            unsupportedMembers ?? ArchiveUnsupportedMember.Fail);
    }

    private sealed record Request(string Action, List<string> Paths, List<int> Ordinals, HashSet<string> Entries,
        string? Destination, int MaxZipPrefixBytes, string? PasswordEnvironmentVariable,
        ArchiveUnsupportedMember UnsupportedMembers);
}
