using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Tool.Commands.Convert;
using OfficeIMO.Workflows;
using OfficeIMO.Workflows.IWork;

namespace OfficeIMO.Tool.Commands.Workflow;

internal static class WorkflowBatchCommand {
    internal static async Task<int> RunAsync(string[] args, TextWriter output, TextWriter error, CancellationToken token) {
        if (args.Length == 1 && args[0] is "--help" or "-h") {
            await output.WriteLineAsync(WorkflowCommand.Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }
        WorkflowBatchArguments parsed = Parse(args);
        var settings = parsed.Settings;
        settings.AllowEmpty = parsed.AllowEmpty;
        if (parsed.SaveJobPath is { } jobPath) {
            string fullPath = Path.GetFullPath(jobPath);
            string sourceBase = Environment.CurrentDirectory;
            settings = settings with {
                InputDirectory = settings.InputDirectory == null ? null : Path.GetFullPath(settings.InputDirectory, sourceBase),
                InputPaths = settings.InputPaths?.Select(path => Path.GetFullPath(path, sourceBase)).ToArray(),
                OutputDirectory = Path.GetFullPath(settings.OutputDirectory, sourceBase),
                ResumeFrom = settings.ResumeFrom == null ? null : Path.GetFullPath(settings.ResumeFrom, sourceBase)
            };
            settings.SourcePasswordEnvironmentVariable = parsed.SourcePasswordVariable;
            settings.PdfPasswordEnvironmentVariable = parsed.PdfPasswordVariable;
            token.ThrowIfCancellationRequested();
            settings.Save(fullPath);
            await output.WriteLineAsync(fullPath).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }
        settings.SourcePasswordEnvironmentVariable = parsed.SourcePasswordVariable;
        settings.PdfPasswordEnvironmentVariable = parsed.PdfPasswordVariable;
        settings.ResolveEnvironmentVariable = Environment.GetEnvironmentVariable;
        foreach (string reference in new[] { parsed.SourcePasswordVariable, parsed.PdfPasswordVariable }.OfType<string>())
            if (string.IsNullOrEmpty(Environment.GetEnvironmentVariable(reference)))
                throw new WorkflowUsageException("The password environment variable is missing or empty: " + reference);

        settings.AllowEmpty = parsed.AllowEmpty;
        OfficeWorkflow.RegisterConversions();
        IWorkWorkflow.RegisterConversions();
        var progress = new WorkflowBatchOutput(output, error, parsed.Format, parsed.Verbose);
        var result = await OfficeConverter.ConvertBatchAsync(settings, progress, token).ConfigureAwait(false);
        progress.Complete(result, parsed.AllowEmpty);
        return ExitCode(result, parsed.AllowEmpty);
    }

    internal static WorkflowBatchArguments Parse(string[] args) {
        var paths = new List<string>();
        var extensions = new List<string>();
        var settings = new OfficeBatchOptions { OutputDirectory = "", ConversionOptions = new OfficeConversionOptions { WordLoad = new OfficeIMO.Word.WordLoadOptions { LossPolicy = OfficeLossPolicy.Fail } } };
        var text = new PdfTextImportOptions();
        OfficeIMO.OpenDocument.Odg.Pdf.OdgPdfExportOptions? diagram = null;
        var seen = new HashSet<string>(StringComparer.Ordinal);
        bool allowEmpty = false, verbose = false, targetSet = false;
        string? format = null, saveJob = null, sourcePasswordVariable = null, pdfPasswordVariable = null;
        for (int index = 0; index < args.Length; index++) {
            string option = args[index];
            if (!option.StartsWith("--", StringComparison.Ordinal)) { paths.Add(option); continue; }
            if (option != "--source-extension" && !seen.Add(option)) throw new WorkflowUsageException("Duplicate batch option: " + option);
            if (option == "--retry-failed") { settings.RetryFailed = true; continue; }
            if (option == "--no-recursive") { settings.Recursive = false; continue; }
            if (option == "--allow-empty") { allowEmpty = true; continue; }
            if (option == "--verbose") { verbose = true; continue; }
            if (option is "--source-password" or "--pdf-password")
                throw new WorkflowUsageException("Passwords are not accepted on the command line. Use " + option + "-env <name> with an environment variable.");
            if (option == "--allow-legacy-loss") { settings.ConversionOptions.WordLoad!.LossPolicy = OfficeLossPolicy.Report; continue; }
            if (option == "--require-no-loss") { settings.ConversionOptions.LossPolicy = OfficeLossPolicy.Fail; continue; }
            if (++index >= args.Length) throw new WorkflowUsageException("Missing value for " + option);
            string value = args[index];
            switch (option) {
                case "--input-directory": settings.InputDirectory = value; break;
                case "--output-directory": settings.OutputDirectory = value; break;
                case "--checkpoint": settings.ResumeFrom = Path.Combine(value, "plan.json"); break;
                case "--target": settings.TargetExtension = value; targetSet = true; break;
                case "--route": settings.ConversionRouteId = value; break;
                case "--source-password-env": sourcePasswordVariable = value; break;
                case "--pdf-password-env": pdfPasswordVariable = value; break;
                case "--format": format = value switch { "json" or "ndjson" => value, _ => throw new WorkflowUsageException("Choose batch format: json or ndjson.") }; break;
                case "--save-job": saveJob = value; break;
                case "--pages": settings.ConversionOptions.PdfLoad = new PdfLoadOptions { PageSelector = OfficePageSelector.Parse(value), Password = settings.ConversionOptions.PdfLoad?.Password }; break;
                case "--source-extension": extensions.Add(value); break;
                case "--culture":
                    if (!ConvertCulture.TryParse(value, out CultureInfo? culture, out string cultureError)) throw new WorkflowUsageException(cultureError);
                    settings.ConversionOptions.Culture = culture;
                    break;
                case "--text-encoding": text.EncodingName = value; break;
                case "--tab-size": text.TabSize = Number(value, option, 32); break;
                case "--concurrency": settings.MaxParallelism = Number(value, option, 32); break;
                case "--max-files": settings.MaxFiles = Number(value, option, int.MaxValue); break;
                case "--max-input-bytes": settings.MaxInputBytes = Bytes(value, option); break;
                case "--max-output-bytes": settings.MaxOutputBytes = Bytes(value, option); break;
                case "--max-xml-characters-in-part": settings.MaxXmlCharactersInPart = Bytes(value, option); break;
                case "--diagram-max-pages":
                    (diagram ??= new()).PdfOptions.MaxGeneratedPages = Number(value, option, int.MaxValue);
                    break;
                case "--diagram-layers":
                    (diagram ??= new()).ForPrint = value switch {
                        "print" => true, "screen" => false, _ => throw new WorkflowUsageException("Choose diagram layers: screen or print.")
                    };
                    break;
                case "--profile": settings.OutputProfile = EnumValue<OfficeConversionProfile>(value, option); break;
                case "--conflict": settings.FileConflict = EnumValue<OfficeFileConflictPolicy>(value, option); break;
                default: throw new WorkflowUsageException("Unknown batch option: " + option);
            }
        }
        if (string.IsNullOrWhiteSpace(settings.OutputDirectory)) throw new WorkflowUsageException("Batch conversion requires --output-directory.");
        settings.InputPaths = paths.Count == 0 ? null : paths.ToArray();
        settings.Extensions = extensions.Count == 0 ? null : extensions.ToArray();
        settings.ConversionOptions.PlainTextPdf = text;
        if (diagram != null) settings.ConversionOptions.RouteOptions = new OfficeWorkflowRouteOptions { Draw = diagram };
        // A route names its own target, so --route json-yaml needs no --target yaml.
        if (!targetSet && settings.ConversionRouteId is { } routeId
            && OfficeConversionCapabilityCatalog.All.FirstOrDefault(route => string.Equals(route.Id, routeId, StringComparison.OrdinalIgnoreCase)) is { } named)
            settings.TargetExtension = named.TargetExtension;
        return new(settings, allowEmpty, format, saveJob, sourcePasswordVariable, pdfPasswordVariable, verbose);
    }

    internal static int ExitCode(OfficeBatchReport report, bool allowEmpty) {
        OfficeBatchSummary result = report.Summary;
        return (int)(result.Canceled ? OfficeImoToolExitCode.Cancelled : result.FailureSummary != null || result.Failed > 0 || (!allowEmpty && result.Selected == 0)
            ? OfficeImoToolExitCode.OperationFailed : OfficeImoToolExitCode.Success);
    }

    internal static string? ReadSecret(string? variableName) {
        if (variableName is null) return null;
        if (string.IsNullOrWhiteSpace(variableName) || variableName.Any(char.IsControl) || variableName.Contains('='))
            throw new WorkflowUsageException("Choose a valid password environment-variable name.");
        string? value = Environment.GetEnvironmentVariable(variableName);
        if (string.IsNullOrEmpty(value)) throw new WorkflowUsageException("Environment variable '" + variableName + "' is missing or empty.");
        return value;
    }

    private static int Number(string value, string option, int maximum) => int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int number)
        && number > 0 && number <= maximum ? number : throw new WorkflowUsageException("Invalid " + option);
    private static long Bytes(string value, string option) => long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out long number)
        && number > 0 ? number : throw new WorkflowUsageException("Invalid " + option);
    private static T EnumValue<T>(string value, string option) where T : struct, Enum => Enum.TryParse<T>(value, true, out var parsed)
        && Enum.IsDefined(parsed) ? parsed : throw new WorkflowUsageException("Invalid " + option);

}

internal sealed record WorkflowBatchArguments(OfficeBatchOptions Settings, bool AllowEmpty, string? Format,
    string? SaveJobPath, string? SourcePasswordVariable, string? PdfPasswordVariable, bool Verbose);
