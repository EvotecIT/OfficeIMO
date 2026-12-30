using System.Globalization;

namespace OfficeIMO.Tool.Commands.Reader;

internal enum ReaderToolCommand {
    Help,
    Read,
    Folder,
    Capabilities
}

internal enum ReaderToolOutputFormat {
    Markdown,
    Json,
    Text
}

internal sealed class ReaderToolArguments {
    internal const long DefaultMaxInputBytes = 512L * 1024L * 1024L;

    internal ReaderToolCommand Command { get; private set; }
    internal ReaderToolOutputFormat Format { get; private set; }
    internal string? InputPath { get; private set; }
    internal string? SourceName { get; private set; }
    internal string? OutputPath { get; private set; }
    private bool OutputDirectorySpecified { get; set; }
    internal string? AssetsPath { get; private set; }
    internal int Concurrency { get; private set; } = 4;
    internal int MaxFiles { get; private set; } = int.MaxValue;
    internal long? MaxTotalBytes { get; private set; }
    internal long MaxInputBytes { get; private set; } = DefaultMaxInputBytes;
    internal bool Recurse { get; private set; } = true;
    internal bool Force { get; private set; }
    internal bool SkipExisting { get; private set; }
    internal bool ContinueOnError { get; private set; }
    private bool ConcurrencySpecified { get; set; }
    private bool FolderLimitSpecified { get; set; }
    private bool InputLimitSpecified { get; set; }
    private bool RecursionSpecified { get; set; }
    private string? FormatOption { get; set; }

    internal static ReaderToolArguments Parse(string[] args) {
        ArgumentNullException.ThrowIfNull(args);
        if (args.Length == 0 || IsHelp(args[0])) {
            return new ReaderToolArguments { Command = ReaderToolCommand.Help };
        }

        var parsed = new ReaderToolArguments {
            Command = ParseCommand(args[0])
        };
        parsed.Format = parsed.Command == ReaderToolCommand.Capabilities
            ? ReaderToolOutputFormat.Text
            : ReaderToolOutputFormat.Markdown;

        for (int index = 1; index < args.Length; index++) {
            string token = args[index];
            if (IsHelp(token)) {
                parsed.Command = ReaderToolCommand.Help;
                return parsed;
            }

            switch (token) {
                case "--format":
                case "--target":
                    parsed.Format = ParseFormat(NextValue(args, ref index, token));
                    parsed.FormatOption = token;
                    break;
                case "--output":
                case "-o":
                    parsed.OutputPath = NextValue(args, ref index, token);
                    break;
                case "--output-directory":
                    parsed.OutputPath = NextValue(args, ref index, token);
                    parsed.OutputDirectorySpecified = true;
                    break;
                case "--assets":
                    parsed.AssetsPath = NextValue(args, ref index, token);
                    break;
                case "--name":
                    parsed.SourceName = NextValue(args, ref index, token);
                    break;
                case "--concurrency":
                    parsed.Concurrency = ParseBoundedInt(NextValue(args, ref index, token), token, 1, 64);
                    parsed.ConcurrencySpecified = true;
                    break;
                case "--max-files":
                    parsed.MaxFiles = ParseBoundedInt(NextValue(args, ref index, token), token, 1, int.MaxValue);
                    parsed.FolderLimitSpecified = true;
                    break;
                case "--max-total-bytes":
                    parsed.MaxTotalBytes = ParsePositiveLong(NextValue(args, ref index, token), token);
                    parsed.FolderLimitSpecified = true;
                    break;
                case "--max-input-bytes":
                    parsed.MaxInputBytes = ParsePositiveLong(NextValue(args, ref index, token), token);
                    parsed.InputLimitSpecified = true;
                    break;
                case "--recursive":
                    parsed.Recurse = true;
                    parsed.RecursionSpecified = true;
                    break;
                case "--continue-on-error":
                    parsed.ContinueOnError = true;
                    break;
                case "--skip-existing":
                    parsed.SkipExisting = true;
                    break;
                case "--force":
                    parsed.Force = true;
                    break;
                case "--no-recursive":
                    parsed.Recurse = false;
                    parsed.RecursionSpecified = true;
                    break;
                default:
                    if (token.StartsWith("-", StringComparison.Ordinal) && token != "-") {
                        throw new ReaderToolUsageException("Unknown option '" + token + "'.");
                    }
                    if (parsed.InputPath != null) {
                        throw new ReaderToolUsageException("Only one input path may be specified.");
                    }
                    parsed.InputPath = token;
                    break;
            }
        }

        parsed.Validate();
        return parsed;
    }

    private void Validate() {
        if (Command == ReaderToolCommand.Capabilities) {
            if (InputPath != null || SourceName != null || AssetsPath != null || OutputPath != null || Force ||
                ConcurrencySpecified || FolderLimitSpecified || InputLimitSpecified || RecursionSpecified || ContinueOnError || SkipExisting) {
                throw new ReaderToolUsageException("The capabilities command does not accept input or output paths.");
            }
            if (FormatOption == "--target") {
                throw new ReaderToolUsageException("The capabilities command takes --format text|json.");
            }
            if (Format == ReaderToolOutputFormat.Markdown) {
                throw new ReaderToolUsageException("Capabilities format must be 'text' or 'json'.");
            }
            return;
        }

        if (string.IsNullOrWhiteSpace(InputPath)) {
            throw new ReaderToolUsageException("The " + Command.ToString().ToLowerInvariant() + " command requires an input path.");
        }
        if (FormatOption == "--format") {
            throw new ReaderToolUsageException("Choose the document format with --target markdown|json.");
        }
        if (Format == ReaderToolOutputFormat.Text) {
            throw new ReaderToolUsageException("Document format must be 'markdown' or 'json'.");
        }

        if (Command == ReaderToolCommand.Read) {
            if (InputPath == "-" && string.IsNullOrWhiteSpace(SourceName)) {
                SourceName = "stdin.txt";
            } else if (InputPath != "-" && SourceName != null) {
                throw new ReaderToolUsageException("--name is only valid when reading standard input.");
            }
            if (ConcurrencySpecified || FolderLimitSpecified || RecursionSpecified || ContinueOnError || SkipExisting) {
                throw new ReaderToolUsageException("Folder traversal options are only valid with the folder command.");
            }
            if (OutputDirectorySpecified) {
                throw new ReaderToolUsageException("The read command writes one file: use --output <file|->.");
            }
            return;
        }

        if (SkipExisting && Force) {
            throw new ReaderToolUsageException("Use either --skip-existing, to keep earlier output, or --force, to replace it.");
        }
        if (InputPath == "-") {
            throw new ReaderToolUsageException("The folder command does not read from standard input.");
        }
        if (!OutputDirectorySpecified || string.IsNullOrWhiteSpace(OutputPath) || OutputPath == "-") {
            throw new ReaderToolUsageException("The folder command requires --output-directory <directory>.");
        }
        if (SourceName != null) {
            throw new ReaderToolUsageException("--name is only valid when reading standard input.");
        }
    }

    private static ReaderToolCommand ParseCommand(string value) {
        return value.ToLowerInvariant() switch {
            "read" => ReaderToolCommand.Read,
            "folder" => ReaderToolCommand.Folder,
            "capabilities" => ReaderToolCommand.Capabilities,
            _ => throw new ReaderToolUsageException("Unknown command '" + value + "'.")
        };
    }

    private static ReaderToolOutputFormat ParseFormat(string value) {
        return value.ToLowerInvariant() switch {
            "markdown" or "md" => ReaderToolOutputFormat.Markdown,
            "json" => ReaderToolOutputFormat.Json,
            "text" => ReaderToolOutputFormat.Text,
            _ => throw new ReaderToolUsageException("Unknown format '" + value + "'.")
        };
    }

    private static string NextValue(string[] args, ref int index, string option) {
        if (++index >= args.Length || string.IsNullOrWhiteSpace(args[index])) {
            throw new ReaderToolUsageException(option + " requires a value.");
        }
        return args[index];
    }

    private static int ParseBoundedInt(string value, string option, int minimum, int maximum) {
        if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int parsed) ||
            parsed < minimum || parsed > maximum) {
            throw new ReaderToolUsageException(option + " must be between " + minimum + " and " + maximum + ".");
        }
        return parsed;
    }

    private static long ParsePositiveLong(string value, string option) {
        if (!long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out long parsed) || parsed < 1) {
            throw new ReaderToolUsageException(option + " must be a positive integer.");
        }
        return parsed;
    }

    private static bool IsHelp(string value) {
        return value is "--help" or "-h" or "help";
    }
}

internal sealed class ReaderToolUsageException : Exception {
    internal ReaderToolUsageException(string message) : base(message) { }
}
