using System.Text.Json.Serialization;
using OfficeIMO.Reader;

namespace OfficeIMO.AI;

// Named transport records keep the existing JSON shape and snapshot byte identity without runtime reflection.
internal sealed record OfficeAISnapshotPayload(string sourceHash, IEnumerable<OfficeAISnapshotEvidence> evidence, int[] pages,
    string pageProvenance, bool hasSourceDiagnostics, IEnumerable<OfficeAISnapshotImage> images);
// The snapshot hash binds the property names evidence had when it was first persisted, so these keep `Page`.
internal sealed record OfficeAISnapshotEvidence(string Id, string Kind, string Text, int? Page, string? SourceBlockId) {
    public OfficeDocumentRecognitionEvidence? Recognition { get; init; }
    public string? SourceAnchor { get; init; }
    public OfficeAISnapshotLocation? SourceLocation { get; init; }
    public OfficeAIRegion? Region { get; init; }

    internal static OfficeAISnapshotEvidence From(OfficeAIEvidence evidence) =>
        new(evidence.Id, evidence.Kind, evidence.Text, evidence.PageNumber, evidence.SourceBlockId) {
            Recognition = evidence.Recognition, SourceAnchor = evidence.SourceAnchor,
            SourceLocation = OfficeAISnapshotLocation.From(evidence.SourceLocation), Region = evidence.Region
        };
}
internal sealed record OfficeAISnapshotLocation {
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? Path { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public int? Page { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public int? Slide { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? Sheet { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public string? A1Range { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public int? TableIndex { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public int? TableRowNumber { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public int? SourceBlockIndex { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public int? StartLine { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] public int? EndLine { get; init; }

    internal static OfficeAISnapshotLocation? From(OfficeAISourceLocation? location) => location == null ? null : new() {
        Path = location.Path, Page = location.PageNumber, Slide = location.Slide, Sheet = location.Sheet, A1Range = location.A1Range,
        TableIndex = location.TableIndex, TableRowNumber = location.TableRowNumber, SourceBlockIndex = location.SourceBlockIndex,
        StartLine = location.StartLine, EndLine = location.EndLine
    };
}
internal sealed record OfficeAISnapshotImage(string Id, int Page, string MediaType, int Width, int Height, string ContentHash);
internal sealed record OfficeAIReportPayload(string schema, OfficeAIReportSource source, IReadOnlyList<OfficeAIEvidence> evidence,
    IEnumerable<OfficeAIReportImage> images, OfficeAIResult result);
internal sealed record OfficeAIReportSource(string SourceHash, string SnapshotHash, int SourceByteLength,
    string PageProvenance, IReadOnlyList<int> Pages);
internal sealed record OfficeAIReportImage(string Id, int Page, string MediaType, int Width, int Height, int ByteLength, string ContentHash);
internal sealed record OfficeAIPlanningPayload(string schema, string sourceHash, string snapshotHash, string pageProvenance,
    string operation, string? instruction, string? conversationContext, OfficeAIResultLimits resultLimits,
    IEnumerable<OfficeAIPlanningField> fields, IEnumerable<OfficeAIPlanningEvidence> evidence, IEnumerable<OfficeAIPlanningImage> images);
internal sealed record OfficeAIResultLimits(int maxResultItems, int maxTableCells, int maxTableColumns);
internal sealed record OfficeAIPlanningField(string key, string name, string type, string? dateFormat);
internal sealed record OfficeAIPlanningEvidence(string id, string kind, string text, int? page,
    OfficeDocumentRecognitionEvidence? recognition, string? sourceBlockId, string? sourceAnchor, OfficeAISnapshotLocation? sourceLocation);
internal sealed record OfficeAIPlanningImage(string id, int page, int width, int height);
internal sealed record OfficeAISynthesisPayload(string schema, string operation, string? instruction, string? conversationContext,
    OfficeAISynthesisCoverage coverage, int maxResultItems, IEnumerable<OfficeAISynthesisDraft> drafts);
internal sealed record OfficeAISynthesisCoverage(int omittedEvidenceCount, IReadOnlyList<int> emptyPages, bool sourceReaderDiagnostics);
internal sealed record OfficeAISynthesisDraft(string id, string text, IEnumerable<OfficeAISynthesisSource> sources);
internal sealed record OfficeAISynthesisSource(string EvidenceId, int? Page, string? Quote, bool QuoteMatched,
    OfficeDocumentRecognitionEvidence? Recognition);

[JsonSourceGenerationOptions(GenerationMode = JsonSourceGenerationMode.Metadata)]
[JsonSerializable(typeof(OfficeAISnapshotPayload))]
[JsonSerializable(typeof(OfficeAIPlanningPayload))]
[JsonSerializable(typeof(OfficeAISynthesisPayload))]
internal sealed partial class OfficeAIJsonContext : JsonSerializerContext;

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase, WriteIndented = true,
    UseStringEnumConverter = true, GenerationMode = JsonSourceGenerationMode.Metadata)]
[JsonSerializable(typeof(OfficeAIReportPayload))]
internal sealed partial class OfficeAIReportJsonContext : JsonSerializerContext;
