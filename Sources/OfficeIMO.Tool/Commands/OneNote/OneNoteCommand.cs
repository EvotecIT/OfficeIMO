using System.Globalization;
using OfficeIMO.OneNote;

namespace OfficeIMO.Tool.Commands.OneNote;

internal static class OneNoteCommand {
    internal const string Usage = """
OfficeIMO.Tool - OneNote sections and notebooks

Usage:
  officeimo onenote extract-files <input> --output-directory <folder> [--include <kind>[,<kind>...]]
             [--max-file-bytes <bytes>] [--format json|text]

Inputs are OneNote sections (.one), notebooks (.onetoc2, read with the sections in its folder) and
notebook packages (.onepkg).
Kinds: attachments, images, media or all. The default is attachments.
Each file is written to the output folder as <sha256><extension>, so a file attached several times is
written once and files already in the folder are kept. Files larger than --max-file-bytes (default 512 MiB)
and files whose content is not stored in the section are listed with a skip reason. The input is never changed.
JSON is the default output and carries a versioned schema identifier.
""";

    internal static async Task<int> RunAsync(string[] args, TextWriter standardOutput, TextWriter standardError,
        CancellationToken cancellationToken = default) {
        OneNoteArguments parsed;
        try {
            parsed = OneNoteArguments.Parse(args);
        } catch (ArgumentException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            await standardError.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        }
        if (parsed.Help) {
            await standardOutput.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }

        string input = Path.GetFullPath(parsed.Input!);
        if (!File.Exists(input)) {
            await standardError.WriteLineAsync("Input file was not found: " + input).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.InputNotFound;
        }
        if (!OneNoteFileExtraction.IsSupported(input)) {
            await standardError.WriteLineAsync("File extraction reads OneNote sections (.one), notebooks (.onetoc2) and packages (.onepkg).").ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        }

        OneNoteFileExtractionResultDto result;
        try {
            result = OneNoteFileExtraction.Extract(input, Path.GetFullPath(parsed.Output!), parsed.Options, null, cancellationToken);
        } catch (OperationCanceledException) {
            await standardError.WriteLineAsync("OneNote file extraction cancelled.").ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (OneNoteExtractionOutputException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OutputFailed;
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or FormatException or IOException or UnauthorizedAccessException) {
            await standardError.WriteLineAsync("The OneNote file could not be read: " + exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        }

        if (parsed.Json) {
            await standardOutput.WriteLineAsync(OneNoteFileExtraction.Serialize(result)).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }
        OneNoteFileExtractionTotalsDto totals = result.Totals;
        await standardOutput.WriteLineAsync(totals.Found + " file(s) found | " + totals.UniqueFiles + " written to " + result.Output +
            (totals.Skipped == 0 ? string.Empty : " | " + totals.Skipped + " skipped")).ConfigureAwait(false);
        foreach (OneNoteExtractedFileDto file in result.Files) {
            await standardOutput.WriteLineAsync("  " + file.Kind + " | " + (file.FileName ?? "(unnamed)") + " | " + file.SectionPath + " / " + file.PageTitle +
                " | " + (file.OutputName ?? "skipped: " + file.SkipReason)).ConfigureAwait(false);
        }
        return (int)OfficeImoToolExitCode.Success;
    }
}

internal sealed class OneNoteArguments {
    internal bool Help { get; private set; }
    internal string? Input { get; private set; }
    internal string? Output { get; private set; }
    internal bool Json { get; private set; } = true;
    internal OneNoteFileExtractionOptions Options { get; private set; } = new();

    internal static OneNoteArguments Parse(string[] args) {
        var parsed = new OneNoteArguments();
        if (args.Length == 0 || args[0] is "help" || args.Any(argument => argument is "--help" or "-h")) {
            parsed.Help = true;
            return parsed;
        }
        if (args[0] != "extract-files") throw new ArgumentException("Unknown onenote command '" + args[0] + "'.");
        string[]? include = null;
        long? maxFileBytes = null;
        for (int index = 1; index < args.Length; index++) {
            string token = args[index];
            switch (token) {
                case "--format":
                    parsed.Json = Read(args, ref index, token) switch {
                        "json" => true,
                        "text" => false,
                        string value => throw new ArgumentException("Unknown format '" + value + "'.")
                    };
                    break;
                case "--output-directory":
                    parsed.Output = Read(args, ref index, token);
                    break;
                case "--include":
                    include = Read(args, ref index, token).Split(',');
                    break;
                case "--max-file-bytes":
                    string text = Read(args, ref index, token);
                    if (!long.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out long bytes) || bytes < 1) {
                        throw new ArgumentException("--max-file-bytes requires a positive whole number.");
                    }
                    maxFileBytes = bytes;
                    break;
                default:
                    if (token.StartsWith("-", StringComparison.Ordinal) || parsed.Input != null) throw new ArgumentException("Unexpected argument '" + token + "'.");
                    parsed.Input = token;
                    break;
            }
        }
        if (parsed.Input == null) throw new ArgumentException("An input file is required.");
        if (string.IsNullOrWhiteSpace(parsed.Output)) throw new ArgumentException("--output-directory <folder> is required.");
        parsed.Options = OneNoteFileExtraction.CreateOptions(include, maxFileBytes);
        return parsed;
    }

    private static string Read(string[] args, ref int index, string option) {
        if (index + 1 >= args.Length) throw new ArgumentException(option + " requires a value.");
        return args[++index];
    }
}
