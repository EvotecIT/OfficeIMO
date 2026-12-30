using OfficeIMO.Workflows;
using OfficeIMO.Tool.Commands.Reader;
using System.Text;

namespace OfficeIMO.Tool.Commands.Convert;

internal static class ConvertCommand {
    internal const string Usage = """
OfficeIMO.Tool - document conversion

Usage:
  officeimo convert <input> [output] [--output <file>] [--force]
                    [--max-input-bytes <bytes>] [--max-output-bytes <bytes>]
                    [--max-characters-in-part <characters>]
                    [--text-encoding <name>] [--tab-size 1..32] [--allow-legacy-loss]
                    [--diagram-layers screen|print] [--diagram-max-pages <count>] [--require-no-loss] [--text-only]
                    [--project-format mpp14|mpp12|mpp9|mpp8] [--project-currency CODE]
                    [--culture <name>]
                    [--epub-layout auto|reflowable|fixed-layout]
                    [--ocr] [--ocr-language <language>] [--ocr-pages <ranges>]
                    [--ocr-provider-assembly <file>]
                    [--epub-profile standard|kobo|send-to-kindle|eink-compact|eink-large] [--epub-grayscale]
  officeimo convert <data-input> <data-output> [--select <path>] [--columns <path,...>]
                    [--root-name <name>] [--sheet <name>] [--range <A1:B2>] [--culture <name>] [--require-no-loss] [--force]
  officeimo convert <input.pages|input.numbers|input.key> [output.docx|output.xlsx|output.pptx|output.pdf]
                    [--iwork-mode auto|editable|visual] [--allow-partial]
                    [--allow-incomplete-preview] [--normalize-worksheet-names]
                    [--keynote-pdf-layout notes|slides] [--culture <name>]
                    [--max-input-bytes <bytes>] [--max-output-bytes <bytes>] [--force]
  officeimo convert <input> <output.md|output.markdown|output.json>
                    [--assets <directory>] [--max-input-bytes <bytes>] [--force]

The input and output extensions select one of the routes listed below from the shared OfficeIMO
conversion catalog; the default output is a sibling PDF. Existing output is refused unless --force is given.
--text-encoding and --tab-size apply to TXT-to-PDF; --allow-legacy-loss accepts reported loss when
reading DOC input. --require-no-loss rejects source and output fidelity losses before publishing; it is
not available for DOC, DOCX, TXT, XLSX or PPTX to PDF.
--culture formats numbers, dates and chart labels for a language such as pl-PL. With CSV or TSV data it
also reads their numbers and dates. Routes that keep typed values or copy the source text refuse it.
Email PDF renders the message with its headers, styled body, inline images and attachment list.
MSG to EML reports omitted Outlook-specific metadata. Use --require-no-loss to refuse that omission.
Other reported fidelity losses block MSG to EML and TNEF (winmail.dat) to MSG.
EPUB PDF renders styled chapters in reading order and includes a navigation outline.
Use --text-only to select the Reader text projection for email or EPUB.
PDF to EPUB automatically keeps unresolved pages fixed and reflows the rest. Use --epub-layout to override.
Use --ocr with --ocr-provider-assembly to recognize pages without body text using Tesseract.
--ocr-language and --ocr-pages imply OCR. The page ranges restrict recognition without removing pages.
Kobo output requires a .kepub.epub path. Send to Kindle reports offline compatibility findings.
The e-ink presets resize supported raster images. Add --epub-grayscale to convert their pixels to grayscale.
Draw PDF output keeps source page dimensions and uses print-visible layers by default.
DjVu PDF output preserves scan pixels, page sizes and existing searchable text.
Publisher PDF output keeps source page dimensions and reports fidelity losses.
Data routes convert between JSON, JSON Lines, YAML, TOML, XML, CSV, TSV and XLSX and report each loss
on standard error. JSON input can also be .jsonc (comments, trailing commas) or .json5. --select takes the rows from a path such as data.items, --columns fixes the table
columns and their order, --root-name names the XML root, and --sheet and --range choose the XLSX cells.
Apple Office and PDF output use the shared iWork workflow adapter and write structured JSON evidence.
Apple PDF requires complete editable reconstruction; previews and partial policies are rejected.
Choose --keynote-pdf-layout notes to include speaker notes, or slides to omit them with a diagnostic.
Defaults reject partial editable reconstruction and previews without known complete coverage.
Apple workflow conversion accepts ZIP files and directory bundles.
Notebook .md output includes saved images through the shared conversion route. Use --assets or
the .markdown destination extension to select Reader extraction. Reader also handles other Markdown
output and JSON output from sources without a data route.
Use 'officeimo read <input> --target json' for the Reader JSON of a data file.
""";

    internal static async Task<int> RunAsync(
        string[] args,
        Stream standardInput,
        Stream standardOutput,
        TextWriter standardError,
        CancellationToken cancellationToken = default) {
        ConvertRoute route;
        try {
            route = ConvertRoute.Parse(args);
        } catch (ConvertUsageException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            await standardError.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        }

        if (route.Help) {
            await WriteUtf8Async(standardOutput, Usage + Environment.NewLine + RouteConvertCommand.RouteList(), cancellationToken).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }

        if (route.Format == ConvertOutputFormat.IWork) {
            return await IWorkConvertCommand.RunAsync(args, standardOutput, standardError, cancellationToken).ConfigureAwait(false);
        }

        if (route.Format == ConvertOutputFormat.Route) {
            return await RouteConvertCommand.RunAsync(
                args,
                standardOutput,
                standardError,
                cancellationToken).ConfigureAwait(false);
        }

        using var readerOutput = new StreamWriter(
            standardOutput,
            new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            bufferSize: 1024,
            leaveOpen: true) { AutoFlush = true };
        return await ReaderCommand.RunAsync(
            route.ReaderArguments,
            standardInput,
            readerOutput,
            standardError,
            cancellationToken).ConfigureAwait(false);
    }

    private static async Task WriteUtf8Async(Stream output, string value, CancellationToken cancellationToken) {
        byte[] bytes = Encoding.UTF8.GetBytes(value);
        await output.WriteAsync(bytes.AsMemory(), cancellationToken).ConfigureAwait(false);
    }
}

internal enum ConvertOutputFormat {
    Route,
    IWork,
    Markdown,
    Json
}

internal sealed class ConvertRoute {
    private ConvertRoute() { }

    internal bool Help { get; private init; }
    internal ConvertOutputFormat Format { get; private init; }
    internal string[] ReaderArguments { get; private init; } = [];

    internal static ConvertRoute Parse(string[] args) {
        ArgumentNullException.ThrowIfNull(args);
        if (args.Length == 0 || IsHelp(args[0])) {
            return new ConvertRoute { Help = true };
        }

        string? inputPath = null;
        string? outputPath = null;
        string? optionOutputPath = null;
        string? assetsPath = null;
        string? maxInputBytes = null;
        bool force = false;
        bool hasPdfOnlyOption = false;
        bool hasAppleOnlyOption = false;
        bool hasOutputLimit = false;
        bool hasDataOption = false;
        bool hasCulture = false;

        for (int index = 0; index < args.Length; index++) {
            string token = args[index];
            if (IsHelp(token)) {
                return new ConvertRoute { Help = true };
            }
            switch (token) {
                case "--output":
                case "-o":
                    if (optionOutputPath != null) {
                        throw new ConvertUsageException("Only one output document may be specified.");
                    }
                    optionOutputPath = NextValue(args, ref index, token);
                    break;
                case "--assets":
                    assetsPath = NextValue(args, ref index, token);
                    break;
                case "--max-input-bytes":
                    maxInputBytes = NextValue(args, ref index, token);
                    break;
                case "--max-output-bytes":
                    _ = NextValue(args, ref index, token);
                    hasOutputLimit = true;
                    break;
                case "--culture":
                    if (hasCulture) throw new ConvertUsageException("Specify --culture only once.");
                    if (!ConvertCulture.TryParse(NextValue(args, ref index, token), out _, out string cultureError))
                        throw new ConvertUsageException(cultureError);
                    hasCulture = true;
                    break;
                case "--iwork-mode":
                case "--keynote-pdf-layout":
                    _ = NextValue(args, ref index, token);
                    hasAppleOnlyOption = true;
                    break;
                case "--allow-partial":
                case "--allow-incomplete-preview":
                case "--normalize-worksheet-names":
                    hasAppleOnlyOption = true;
                    break;
                case "--max-characters-in-part":
                case "--text-encoding":
                case "--tab-size":
                case "--diagram-max-pages":
                case "--diagram-layers":
                case "--project-currency":
                case "--project-format":
                case "--epub-profile":
                case "--epub-layout":
                case "--ocr-language":
                case "--ocr-pages":
                case "--ocr-provider-assembly":
                    _ = NextValue(args, ref index, token);
                    hasPdfOnlyOption = true;
                    break;
                case "--ocr":
                case "--epub-grayscale":
                case "--allow-legacy-loss":
                case "--require-no-loss":
                case "--text-only":
                    hasPdfOnlyOption = true;
                    break;
                case "--select":
                case "--columns":
                case "--root-name":
                case "--sheet":
                case "--range":
                    _ = NextValue(args, ref index, token);
                    hasDataOption = true;
                    break;
                case "--force":
                    force = true;
                    break;
                default:
                    if (token.StartsWith("-", StringComparison.Ordinal)) {
                        throw new ConvertUsageException("Unknown option '" + token + "'.");
                    }
                    if (inputPath == null) {
                        inputPath = token;
                    } else if (outputPath == null) {
                        outputPath = token;
                    } else {
                        throw new ConvertUsageException("Only one input and one output document may be specified.");
                    }
                    break;
            }
        }

        if (string.IsNullOrWhiteSpace(inputPath)) {
            throw new ConvertUsageException("The convert command requires an input document.");
        }
        if (outputPath != null && optionOutputPath != null) {
            throw new ConvertUsageException("Specify the output either positionally or with --output, not both.");
        }

        outputPath ??= optionOutputPath;
        bool appleInput = Path.GetExtension(Path.TrimEndingDirectorySeparator(inputPath)).ToLowerInvariant() is ".pages" or ".numbers" or ".key";
        ConvertOutputFormat format = ParseOutputFormat(inputPath, outputPath, assetsPath);
        if (appleInput && format == ConvertOutputFormat.Route) {
            if (assetsPath is not null || hasPdfOnlyOption || hasDataOption) throw new ConvertUsageException("Apple workflow conversion does not accept assets or XML-part limits.");
            return new ConvertRoute { Format = ConvertOutputFormat.IWork };
        }
        if (hasAppleOnlyOption) throw new ConvertUsageException("iWork acceptance options require an Apple-to-Office or Apple-to-PDF conversion.");
        if (format == ConvertOutputFormat.Route) {
            if (assetsPath != null) {
                throw new ConvertUsageException("--assets is only valid for Markdown or JSON output.");
            }
            return new ConvertRoute { Format = format };
        }

        if (hasCulture) throw new ConvertUsageException("--culture does not apply to Reader Markdown or JSON output.");
        if (hasPdfOnlyOption || hasOutputLimit || hasDataOption) {
            throw new ConvertUsageException(
                "Conversion route options and --max-output-bytes do not apply to Reader Markdown or JSON output.");
        }

        var readerArguments = new List<string> {
            "read",
            inputPath,
            "--target",
            format == ConvertOutputFormat.Json ? "json" : "markdown",
            "--output",
            outputPath!
        };
        if (assetsPath != null) {
            readerArguments.Add("--assets");
            readerArguments.Add(assetsPath);
        }
        if (maxInputBytes != null) {
            readerArguments.Add("--max-input-bytes");
            readerArguments.Add(maxInputBytes);
        }
        if (force) readerArguments.Add("--force");

        return new ConvertRoute {
            Format = format,
            ReaderArguments = readerArguments.ToArray()
        };
    }

    // Typed data and standalone notebook Markdown have shared routes. The other Markdown and JSON requests
    // use Reader extraction.
    private static ConvertOutputFormat ParseOutputFormat(string inputPath, string? outputPath, string? assetsPath) {
        if (string.IsNullOrWhiteSpace(outputPath)) return ConvertOutputFormat.Route;
        string extension = Path.GetExtension(outputPath).ToLowerInvariant();
        string inputExtension = OfficeConversionCapabilityCatalog.GetSourceExtension(Path.TrimEndingDirectorySeparator(inputPath)).ToLowerInvariant();
        if (inputExtension.Length > 0 && extension.Length > 0 && ConvertRoutes.FindData(inputExtension, extension) != null) return ConvertOutputFormat.Route;
        if (assetsPath is null && ConvertRoutes.UsesNotebookMarkdown(inputPath, outputPath)) return ConvertOutputFormat.Route;
        if (assetsPath is null && extension == ".md" && inputExtension.Length > 0 &&
            OfficeWorkflowCatalog.Find(inputExtension, extension, executableOnly: true)?.Id.StartsWith("ebook-", StringComparison.Ordinal) == true)
            return ConvertOutputFormat.Route;
        return extension switch {
            ".md" or ".markdown" => ConvertOutputFormat.Markdown,
            ".json" => ConvertOutputFormat.Json,
            _ when ConvertRoutes.IsTarget(extension) || extension is ".docx" or ".xlsx" or ".pptx" => ConvertOutputFormat.Route,
            _ => throw new ConvertUsageException(OfficeIMO.Core.Internal.OfficeRelaxedJson.WhyNotWritten(extension) ??
                "No conversion route writes '" + (extension.Length == 0 ? "(none)" : extension) + "'. Run 'officeimo convert --help' for the supported routes.")
        };
    }

    private static string NextValue(string[] args, ref int index, string option) {
        if (++index >= args.Length || string.IsNullOrWhiteSpace(args[index])) {
            throw new ConvertUsageException(option + " requires a value.");
        }
        return args[index];
    }

    private static bool IsHelp(string value) => value is "help" or "--help" or "-h";
}

internal sealed class ConvertUsageException : Exception {
    internal ConvertUsageException(string message) : base(message) { }
}
