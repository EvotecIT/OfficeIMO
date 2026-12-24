using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;
using OfficeIMO.IWork;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Workflows;
using OfficeIMO.Workflows.IWork;

namespace OfficeIMO.Tool.Commands.Convert;

internal static class IWorkConvertCommand {
    internal static async Task<int> RunAsync(string[] args, Stream output, TextWriter error, CancellationToken token) {
        try {
            string? input = null, destination = null;
            var limits = new OfficeOperationLimits();
            var policy = new IWorkConversionOptions { RequireCompleteVisualCoverage = true };
            PowerPointPdfPageLayout? keynotePdfLayout = null;
            bool force = false;
            for (int index = 0; index < args.Length; index++) {
                string option = args[index];
                string Value() => ++index < args.Length ? args[index] : throw new ConvertUsageException(option + " requires a value.");
                switch (option) {
                    case "--output": case "-o": destination = Value(); break;
                    case "--force": force = true; break;
                    case "--max-input-bytes": limits.MaxInputBytes = Positive(Value(), option); break;
                    case "--max-output-bytes": limits.MaxOutputBytes = Positive(Value(), option); break;
                    case "--allow-partial": policy.KeepPartialEditableContent = true; break;
                    case "--allow-incomplete-preview": policy.RequireCompleteVisualCoverage = false; break;
                    case "--normalize-worksheet-names": policy.NormalizeWorksheetNames = true; break;
                    case "--culture":
                        if (!ConvertCulture.TryParse(Value(), out CultureInfo? culture, out string cultureError)) throw new ConvertUsageException(cultureError);
                        policy.Culture = culture;
                        break;
                    case "--keynote-pdf-layout": keynotePdfLayout = Value() switch {
                        "slides" => PowerPointPdfPageLayout.Slides,
                        "notes" => PowerPointPdfPageLayout.NotesPages,
                        _ => throw new ConvertUsageException("Choose a Keynote PDF layout: notes or slides.")
                    }; break;
                    case "--iwork-mode": policy.Mode = Value() switch {
                        "auto" => IWorkConversionMode.Auto, "editable" => IWorkConversionMode.EditableOnly,
                        "visual" => IWorkConversionMode.VisualOnly,
                        _ => throw new ConvertUsageException("Choose an iWork mode: auto, editable, or visual.")
                    }; break;
                    default:
                        if (option.StartsWith('-')) throw new ConvertUsageException("Unknown option '" + option + "'.");
                        if (input is null) input = option;
                        else if (destination is null) destination = option;
                        else throw new ConvertUsageException("Specify one input and one output.");
                        break;
                }
            }
            if (input is null) throw new ConvertUsageException("Specify an Apple input document.");
            input = Path.TrimEndingDirectorySeparator(input);
            var runner = IWorkWorkflow.CreateRunner(conversionOptions: policy);
            string sourceExtension = Path.GetExtension(input).ToLowerInvariant();
            string targetExtension = destination is null ? sourceExtension switch {
                ".pages" => ".docx", ".numbers" => ".xlsx", ".key" => ".pptx",
                _ => throw new ConvertUsageException("Choose a .pages, .numbers, or .key source.")
            } : Path.GetExtension(destination).ToLowerInvariant();
            string route = runner.ConversionRoutes.SingleOrDefault(item => item.SourceExtensions.Contains(sourceExtension)
                && item.TargetExtension == targetExtension)?.Id
                ?? throw new ConvertUsageException("Choose the matching DOCX, XLSX, PPTX, or PDF destination for this Apple document.");
            if (policy.Culture != null && route == "numbers-xlsx") throw new ConvertUsageException("--culture does not apply to Numbers-to-XLSX conversion, which keeps typed values.");
            IWorkWorkflowOptions? settings = null;
            if (keynotePdfLayout is { } layout) {
                if (route != "keynote-pdf") throw new ConvertUsageException("--keynote-pdf-layout requires Keynote-to-PDF conversion.");
                settings = new IWorkWorkflowOptions { ConversionOptions = policy };
                settings.KeynotePdfOptions.PageLayout = layout;
                if (layout != PowerPointPdfPageLayout.NotesPages) settings.KeynotePdfOptions.Content &= ~PowerPointPdfContent.SpeakerNotes;
            }
            OfficeWorkflowResult result = await runner.RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert, InputPath = Path.GetFullPath(input!),
                OutputPath = destination is null ? null : Path.GetFullPath(destination), ConversionRouteId = route,
                RouteOptions = settings,
                FileConflict = force ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail, Limits = limits
            }, cancellationToken: token).ConfigureAwait(false);
            await JsonSerializer.SerializeAsync(output, result, IWorkConvertReportJson.Type, token).ConfigureAwait(false);
            if (!result.Succeeded) await error.WriteLineAsync(result.Summary).ConfigureAwait(false);
            return result.Status == OfficeWorkflowStatus.Canceled ? (int)OfficeImoToolExitCode.Cancelled : result.FailureKind switch {
                OfficeWorkflowFailureKind.None => (int)OfficeImoToolExitCode.Success,
                OfficeWorkflowFailureKind.ValidationFailed => (int)OfficeImoToolExitCode.Usage,
                OfficeWorkflowFailureKind.InputNotFound => (int)OfficeImoToolExitCode.InputNotFound,
                OfficeWorkflowFailureKind.UnsupportedInput => (int)OfficeImoToolExitCode.UnsupportedInput,
                OfficeWorkflowFailureKind.OutputFailed => (int)OfficeImoToolExitCode.OutputFailed,
                _ => (int)OfficeImoToolExitCode.OperationFailed
            };
        } catch (ConvertUsageException exception) {
            await error.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        } catch (OperationCanceledException) {
            await error.WriteLineAsync("Conversion cancelled.").ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (Exception exception) when (exception is ArgumentException or IOException or UnauthorizedAccessException) {
            await error.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OperationFailed;
        }
    }

    private static long Positive(string value, string option) => long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out long number) && number > 0
        ? number : throw new ConvertUsageException(option + " requires a positive byte count.");
}

[JsonSourceGenerationOptions(WriteIndented = true, PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    UseStringEnumConverter = true, GenerationMode = JsonSourceGenerationMode.Metadata)]
[JsonSerializable(typeof(OfficeWorkflowResult))]
[JsonSerializable(typeof(IReadOnlyList<WorkflowFinding>))]
internal sealed partial class IWorkConvertJsonContext : JsonSerializerContext;

internal static class IWorkConvertReportJson {
    /// <summary>The workflow's own findings keep their published shape; those in the conversion evidence are written as the converter reported them.</summary>
    internal static JsonTypeInfo<OfficeWorkflowResult> Type { get; } = Create();

    private static JsonTypeInfo<OfficeWorkflowResult> Create() {
        var options = new JsonSerializerOptions(IWorkConvertJsonContext.Default.Options) {
            TypeInfoResolver = IWorkConvertJsonContext.Default.WithAddedModifier(WorkflowFinding.Apply)
        };
        return (JsonTypeInfo<OfficeWorkflowResult>)options.GetTypeInfo(typeof(OfficeWorkflowResult));
    }
}

/// <summary>A workflow result's own finding in its published shape: the stage has its own field, and an engine's source, location and loss are among the details.</summary>
internal sealed class WorkflowFinding {
    public string Code { get; init; } = string.Empty;
    public string Message { get; init; } = string.Empty;
    public OfficeDiagnosticSeverity Severity { get; init; }
    public string? Stage { get; init; }
    public IReadOnlyDictionary<string, string> Details { get; init; } = new Dictionary<string, string>();

    /// <summary>Writes a workflow result's own findings, and describes them in its schema, as <see cref="WorkflowFinding"/>.</summary>
    internal static void Apply(JsonTypeInfo type) {
        if (type.Type != typeof(OfficeWorkflowResult)) return;
        int index = type.Properties.Select((property, position) => (property.Name, position)).Single(item => item.Name == "diagnostics").position;
        // The metadata services build the property the way the source generator does, so trimmed and NativeAOT builds keep it.
        JsonPropertyInfo findings = JsonMetadataServices.CreatePropertyInfo(type.Options, new JsonPropertyInfoValues<IReadOnlyList<WorkflowFinding>> {
            IsProperty = true,
            IsPublic = true,
            DeclaringType = typeof(OfficeWorkflowResult),
            PropertyName = nameof(OfficeWorkflowResult.Diagnostics),
            JsonPropertyName = "diagnostics",
            Getter = result => ((OfficeWorkflowResult)result).Diagnostics.Select(From).ToArray()
        });
        type.Properties[index] = findings;
    }

    private static WorkflowFinding From(OfficeDiagnostic diagnostic) => new() {
        Code = diagnostic.Code, Message = diagnostic.Message, Severity = diagnostic.Severity,
        Stage = WorkflowDiagnosticJsonConverter.StageOf(diagnostic), Details = WorkflowDiagnosticJsonConverter.DetailsOf(diagnostic)
    };
}
