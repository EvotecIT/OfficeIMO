using OfficeIMO.Epub;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;
using OfficeIMO.Tool.Commands.Convert;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal static class AgentJson {
    private static readonly IJsonTypeInfoResolver Resolver = AgentJsonContext.Default.WithAddedModifier(WorkflowFinding.Apply);
    private static readonly JsonSerializerOptions Options = new(AgentJsonContext.Default.Options) { TypeInfoResolver = Resolver };

    internal static string Serialize<T>(T value) {
        JsonTypeInfo typeInfo = GetTypeInfo(value);
        return JsonSerializer.Serialize(value, typeInfo);
    }

    internal static JsonElement SerializeToElement<T>(T value) {
        JsonTypeInfo typeInfo = GetTypeInfo(value);
        return JsonSerializer.SerializeToElement(value, typeInfo);
    }

    internal static int Measure<T>(T value) => Serialize(value).Length;

    internal static JsonSerializerOptions CreateSerializerOptions() {
        var options = new JsonSerializerOptions(ModelContextProtocol.McpJsonUtilities.DefaultOptions);
        options.Converters.Insert(0, new JsonStringEnumConverter<PdfEpubLayout>(namingPolicy: null, allowIntegerValues: false));
        options.Converters.Insert(0, new JsonStringEnumConverter<EpubReaderProfile>(namingPolicy: null, allowIntegerValues: false));
        options.TypeInfoResolverChain.Insert(0, Resolver);
        return options;
    }

    internal static string Limit(string? value, int maxCharacters) {
        if (string.IsNullOrEmpty(value) || value!.Length <= maxCharacters) {
            return value ?? string.Empty;
        }
        if (maxCharacters <= 1) return value.Substring(0, maxCharacters);
        return value.Substring(0, maxCharacters - 1) + "…";
    }

    private static JsonTypeInfo GetTypeInfo<T>(T value) {
        Type type = value?.GetType() ?? typeof(T);
        return Options.TryGetTypeInfo(type, out JsonTypeInfo? typeInfo) ? typeInfo
            : throw new NotSupportedException(
                "Compact agent JSON does not support type '" + type.FullName + "'.");
    }
}

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    UseStringEnumConverter = true,
    GenerationMode = JsonSourceGenerationMode.Metadata)]
[JsonSerializable(typeof(AgentAccessEdit))]
[JsonSerializable(typeof(AgentAccessExport))]
[JsonSerializable(typeof(AgentInspectResult))]
[JsonSerializable(typeof(AgentSearchResult))]
[JsonSerializable(typeof(AgentEmailSearchResult))]
[JsonSerializable(typeof(AgentEmailInspectResult))]
[JsonSerializable(typeof(AgentFetchResult))]
[JsonSerializable(typeof(AgentCapabilitiesResult))]
[JsonSerializable(typeof(AgentOperationCapabilitySummary))]
[JsonSerializable(typeof(System.Text.Json.Nodes.JsonNode))]
[JsonSerializable(typeof(AgentConvertResult))]
[JsonSerializable(typeof(IReadOnlyList<WorkflowFinding>))]
[JsonSerializable(typeof(AgentAccessibilityResult))]
[JsonSerializable(typeof(OfficeReportInspection))]
[JsonSerializable(typeof(OfficeIMO.Reporting.ReportSearchResult))]
[JsonSerializable(typeof(OfficeIMO.Reporting.Crystal.CrystalChange))]
[JsonSerializable(typeof(OfficeReportExportResult))]
[JsonSerializable(typeof(OfficeIMO.Workflows.OfficeHiddenDataReportDocument))]
[JsonSerializable(typeof(OfficeIMO.Tool.Commands.OneNote.OneNoteFileExtractionResultDto))]
[JsonSerializable(typeof(AgentIWorkOptions))]
[JsonSerializable(typeof(EpubReaderProfile?))]
[JsonSerializable(typeof(PdfEpubLayout?))]
[JsonSerializable(typeof(AgentPdfWorkflowResult))]
[JsonSerializable(typeof(AgentPdfOcrProvidersResult))]
[JsonSerializable(typeof(AgentPdfPrintPlanResult))]
[JsonSerializable(typeof(OfficeIMO.Ocr.OcrEngineDescriptor[]))]
internal sealed partial class AgentJsonContext : JsonSerializerContext;
