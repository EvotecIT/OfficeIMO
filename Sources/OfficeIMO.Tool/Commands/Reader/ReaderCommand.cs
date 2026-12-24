using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Pdf;

namespace OfficeIMO.Tool.Commands.Reader;

internal static class ReaderCommand {
    internal const string Usage = """
OfficeIMO.Tool - Reader

Usage:
  officeimo reader read <path|-> [--name <source-name>] [--target markdown|json] [--output <file|->] [--assets <directory>]
                                [--max-input-bytes <bytes>] [--force]
  officeimo reader folder <path> --output-directory <directory> [--target markdown|json] [--assets <directory>] [--concurrency <1-64>]
                          [--max-files <count>] [--max-total-bytes <bytes>] [--max-input-bytes <bytes>] [--no-recursive]
                          [--continue-on-error] [--force]
  officeimo reader capabilities [--format text|json]

'officeimo read' is a shortcut for 'officeimo reader read'.
Existing output files and assets are refused unless --force is given.
Folder --continue-on-error publishes readable files individually and reports per-file outcomes as JSON on stdout.
Unsafe output roots or collisions between planned destinations stop the batch before per-file export.
These batch-wide refusals return exit code 6 and report the error on stderr only.
The dependency-bounded tool does not configure OCR or hosted providers.
""";

    internal static async Task<int> RunAsync(
        string[] args,
        Stream standardInput,
        TextWriter standardOutput,
        TextWriter standardError,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(standardInput);
        ArgumentNullException.ThrowIfNull(standardOutput);
        ArgumentNullException.ThrowIfNull(standardError);

        ReaderToolArguments parsed;
        try {
            parsed = ReaderToolArguments.Parse(args);
        } catch (ReaderToolUsageException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            await standardError.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        }

        if (parsed.Command == ReaderToolCommand.Help) {
            await standardOutput.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }

        try {
            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
                .AddAllOfficeIMOHandlers(new ReaderAllOptions {
                    Pdf = parsed.ContinueOnError
                        ? ReaderPdfOptions.CreateIngestionProfile()
                        : new ReaderPdfOptions { IncludeMixedPageOcrCandidates = true }
                })
                .MaxConcurrentReads(parsed.Concurrency)
                .Build();

            return parsed.Command switch {
                ReaderToolCommand.Read => await RunReadAsync(
                    parsed, reader, standardInput, standardOutput, standardError, cancellationToken).ConfigureAwait(false),
                ReaderToolCommand.Folder => await RunFolderAsync(
                    parsed, reader, standardOutput, standardError, cancellationToken).ConfigureAwait(false),
                ReaderToolCommand.Capabilities => await RunCapabilitiesAsync(
                    parsed, reader, standardOutput).ConfigureAwait(false),
                _ => (int)OfficeImoToolExitCode.Usage
            };
        } catch (OperationCanceledException) {
            await standardError.WriteLineAsync("Operation cancelled.").ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (ReaderToolOutputException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OutputFailed;
        } catch (FileNotFoundException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.InputNotFound;
        } catch (DirectoryNotFoundException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.InputNotFound;
        } catch (NotSupportedException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (Exception exception) {
            await standardError.WriteLineAsync(
                "Document read failed: " + (OfficeIMO.Workflows.WorkflowFailureText.Permission(exception) ?? exception.GetType().Name + ": " + exception.Message)).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OperationFailed;
        }
    }

    private static async Task<int> RunReadAsync(
        ReaderToolArguments options,
        OfficeDocumentReader reader,
        Stream standardInput,
        TextWriter standardOutput,
        TextWriter standardError,
        CancellationToken cancellationToken) {
        var readerOptions = new ReaderOptions { MaxInputBytes = options.MaxInputBytes };
        OfficeDocumentReadResult document;
        string? sourcePath = null;
        if (options.InputPath == "-") {
            EnsureOutputCanBeWritten(options);
            document = await reader.ReadDocumentAsync(
                standardInput,
                options.SourceName,
                readerOptions,
                cancellationToken: cancellationToken).ConfigureAwait(false);
        } else {
            sourcePath = Path.TrimEndingDirectorySeparator(Path.GetFullPath(options.InputPath!));
            bool directoryBundle = Directory.Exists(sourcePath) && reader.Capabilities.Any(capability =>
                capability.SupportsDirectoryBundle && capability.Extensions.Contains(
                    Path.GetExtension(sourcePath), StringComparer.OrdinalIgnoreCase));
            if (!File.Exists(sourcePath) && !directoryBundle) {
                throw new FileNotFoundException("Input file '" + sourcePath + "' does not exist.", sourcePath);
            }
            if (directoryBundle) {
                ReaderToolPathSafety.EnsureOutsideInput(sourcePath,
                    options.OutputPath == "-" ? null : options.OutputPath, options.AssetsPath);
            }
            if (!string.IsNullOrWhiteSpace(options.OutputPath) && options.OutputPath != "-") {
                ReaderToolPathSafety.EnsureDistinctFile(sourcePath, options.OutputPath!);
            }
            EnsureOutputCanBeWritten(options);
            document = await reader.ReadDocumentAsync(sourcePath, readerOptions, cancellationToken)
                .ConfigureAwait(false);
        }

        await ReaderToolOutput.WriteSingleDocumentAsync(
            document,
            options.Format,
            options.OutputPath,
            standardOutput,
            options.AssetsPath,
            sourcePath,
            options.Force,
            cancellationToken).ConfigureAwait(false);
        if (options.Format == ReaderToolOutputFormat.Markdown) {
            ReaderToolExtraction extraction = ReaderToolExtraction.FromDocument(document);
            if (extraction.Status != "read" || extraction.DiagnosticCount > 0) {
                await standardError.WriteLineAsync(
                    $"Extraction {extraction.Status}. Diagnostics: {extraction.DiagnosticCount}; OCR candidates: {extraction.OcrCandidateCount}. Use --target json for details.").ConfigureAwait(false);
            }
        }
        return (int)OfficeImoToolExitCode.Success;
    }

    // Checked before reading so a refused overwrite costs no extraction work; publication still refuses a file that appears later.
    private static void EnsureOutputCanBeWritten(ReaderToolArguments options) {
        if (string.IsNullOrWhiteSpace(options.OutputPath) || options.OutputPath == "-" || options.Force || !File.Exists(options.OutputPath)) return;
        throw new ReaderToolOutputException("Output already exists. Use --force to replace it: " + Path.GetFullPath(options.OutputPath!));
    }

    private static async Task<int> RunFolderAsync(
        ReaderToolArguments options,
        OfficeDocumentReader reader,
        TextWriter standardOutput,
        TextWriter standardError,
        CancellationToken cancellationToken) {
        string inputPath = Path.GetFullPath(options.InputPath!);
        if (!Directory.Exists(inputPath)) {
            throw new DirectoryNotFoundException("Input folder '" + inputPath + "' does not exist.");
        }

        string outputPath = Path.GetFullPath(options.OutputPath!);
        string? assetsPath = string.IsNullOrWhiteSpace(options.AssetsPath)
            ? null
            : Path.GetFullPath(options.AssetsPath!);
        ReaderToolPathSafety.EnsureOutsideInput(inputPath, outputPath, assetsPath);

        if (options.ContinueOnError) {
            return await ReaderToolFolderExport.RunAsync(options, reader, inputPath, outputPath, assetsPath,
                standardOutput, cancellationToken).ConfigureAwait(false);
        }

        IReadOnlyList<string> paths = ReaderToolFileDiscovery.FindSupportedFiles(
            inputPath,
            reader,
            options.Recurse,
            options.MaxFiles,
            options.MaxTotalBytes,
            cancellationToken);
        IReadOnlyList<OfficeDocumentReadResult> documents = await reader.ReadDocumentsAsync(
            paths,
            options: new ReaderOptions { MaxInputBytes = options.MaxInputBytes },
            batchOptions: new ReaderBatchOptions {
                MaxDegreeOfParallelism = options.Concurrency,
                MaxDocuments = options.MaxFiles,
                MaxTotalBytes = options.MaxTotalBytes
            },
            cancellationToken: cancellationToken).ConfigureAwait(false);

        await ReaderToolOutput.WriteFolderAsync(
            inputPath,
            outputPath,
            assetsPath,
            paths,
            documents,
            options.Format,
            options.Force,
            cancellationToken).ConfigureAwait(false);
        await standardError.WriteLineAsync("Converted " + paths.Count + " document(s).").ConfigureAwait(false);
        return (int)OfficeImoToolExitCode.Success;
    }

    /// <summary>The extensions the bundled reader handlers accept, as listed by <c>reader capabilities</c>.</summary>
    internal static IEnumerable<string> SupportedExtensions() => new OfficeDocumentReaderBuilder()
        .AddAllOfficeIMOHandlers()
        .Build()
        .Capabilities
        .SelectMany(static capability => capability.Extensions);

    private static async Task<int> RunCapabilitiesAsync(
        ReaderToolArguments options,
        OfficeDocumentReader reader,
        TextWriter standardOutput) {
        if (options.Format == ReaderToolOutputFormat.Json) {
            await standardOutput.WriteLineAsync(reader.GetCapabilityManifestJson(indented: true)).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }

        foreach (ReaderHandlerCapability capability in reader.Capabilities) {
            await standardOutput.WriteLineAsync(
                capability.Id + "\t" + capability.Origin + "\t" + string.Join(",", capability.Extensions)).ConfigureAwait(false);
        }
        return (int)OfficeImoToolExitCode.Success;
    }
}
