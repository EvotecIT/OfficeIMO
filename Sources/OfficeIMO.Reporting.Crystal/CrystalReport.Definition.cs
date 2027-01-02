using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReport {
    /// <summary>Reads the report's declarations and layout without compiling it.</summary>
    /// <remarks>Set <see cref="CrystalReportLoadOptions.UseSavedData"/> to check that the stored rows of the main report are readable.
    /// Use <see cref="ReadSavedRecords(string, CrystalReportLoadOptions?, CancellationToken)"/> to get those rows.</remarks>
    public static CrystalReportDefinition ReadDefinition(string path, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return ReadDefinition(source, options, cancellationToken);
    }

    /// <summary>Reads a definition from the current stream position and leaves the stream open.</summary>
    /// <remarks>Unrecognized content is reported in <see cref="CrystalReportDefinition.Findings"/>. Corrupt framing,
    /// an unreadable root definition, exceeded limits and cancellation stop the read.</remarks>
    public static CrystalReportDefinition ReadDefinition(Stream stream, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var copy = options?.Clone() ?? new CrystalReportLoadOptions();
        copy.Validate();
        var limits = copy.EffectiveLimits();
        return ReadNative(() => InspectDefinition(OfficeLegacyImportBuffer.ReadAll(stream, limits, cancellationToken),
            copy, limits, cancellationToken));
    }

    /// <summary>Asynchronously reads a report's definition without running it.</summary>
    public static async Task<CrystalReportDefinition> ReadDefinitionAsync(string path, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);
        return await ReadDefinitionAsync(source, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously reads from the current position. The caller retains ownership of the stream.</summary>
    public static async Task<CrystalReportDefinition> ReadDefinitionAsync(Stream stream, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var copy = options?.Clone() ?? new CrystalReportLoadOptions();
        copy.Validate();
        var limits = copy.EffectiveLimits();
        byte[] bytes = await ReadBoundedAsync(stream, limits.InputByteBudget(), cancellationToken).ConfigureAwait(false);
        return ReadNative(() => InspectDefinition(bytes, copy, limits, cancellationToken));
    }

    private static CrystalReportDefinition InspectDefinition(byte[] bytes, CrystalReportLoadOptions options,
        LegacyImportLimits limits, CancellationToken token, Action<ReportInventoryInspection>? readiness = null) =>
        ReadFromCompound(bytes, limits, "crystal-report-definition", token, (compound, settings) => {
            var key = options.FormatKey;
            var input = ReadRootDefinition(compound, key, settings, token);
            int inspected = input.Records;
            int decoded = input.Data.Length;
            var budget = new CrystalDefinitionBudget(settings, checkReadiness: readiness is not null);
            var reader = new CrystalDefinitionReader(budget, token, "");
            reader.Read(input.Data);
            var children = new Dictionary<int, byte[]>();
            var unreadable = new Dictionary<int, string>();
            var definitions = new Dictionary<int, CrystalReportDefinition>();
            var scopes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (reader.HasSubreports) {
                var invocations = new List<CrystalSubreportInvocation>();
                try {
                    CrystalSubreportReader.Inspect(input.Data, Child, settings, token, invocations);
                } catch (Exception error) when (IsUnsupportedPart(error)) {
                    reader.Note("CRYSTAL_SUBREPORT_UNSUPPORTED", "Contents", "The subreport placements could not be fully read.");
                }
                // A child can be placed both with and without links. Its parameter declarations
                // need the validated link profile even when an unlinked placement comes first.
                var bindings = new Dictionary<int, CrystalSubreportInvocation>();
                foreach (var candidate in invocations) {
                    token.ThrowIfCancellationRequested();
                    if (candidate.ProblemCode is not null || candidate.Links.Count == 0) continue;
                    if (!bindings.TryGetValue(candidate.Subdocument, out var current) ||
                        candidate.Links.Count > current.Links.Count ||
                        (candidate.Links.Count == 1 && current.Links.Count == 1 &&
                            candidate.Links[0].SelectionField.HasValue && !current.Links[0].SelectionField.HasValue))
                        bindings[candidate.Subdocument] = candidate;
                }
                foreach (var invocation in invocations) {
                    token.ThrowIfCancellationRequested();
                    int id = invocation.Subdocument;
                    string prefix = ChildStreamPrefix(id);
                    CrystalReportDefinition? child = null;
                    try {
                        if (!definitions.TryGetValue(id, out child)) {
                            var childReader = new CrystalDefinitionReader(budget, token, prefix);
                            byte[] childData = Child(id);
                            childReader.Read(childData, bindings.TryGetValue(id, out var linked) ? linked : invocation);
                            if (!InspectStreams(childReader, childData, prefix)) {
                                var partial = childReader.PartialForSearch();
                                reader.IncludeFindings(partial.Findings);
                                try {
                                    reader.AddChild(invocation, partial);
                                } catch (OfficeLimitExceededException) {
                                    // Attaching the exhausted child requires its own placement and link allowance.
                                }
                                return reader.PartialForSearch();
                            }
                            scopes.Add(prefix);
                            child = childReader.Finish();
                            definitions.Add(id, child);
                            reader.IncludeFindings(child.Findings);
                        }
                        if (invocation.ProblemCode is { } problem) {
                            reader.Note(problem, CrystalDefinitionReader.At(invocation.RecordSpan.Offset),
                                "Some links or settings of the embedded report were not interpreted.");
                        }
                    } catch (Exception error) when (IsUnsupportedPart(error)) {
                        reader.Note((error as ReportException)?.Code ?? "CRYSTAL_SUBREPORT_UNSUPPORTED", prefix + "Contents",
                            "The embedded report could not be read.");
                    }
                    reader.AddChild(invocation, child);
                }
            }

            if (!InspectStreams(reader, input.Data, "", scopes)) return reader.PartialForSearch();
            if (options.UseSavedData && reader.Directory.Diagnostic is null) {
                try {
                    if (reader.Directory.Index is not { } catalog) throw MissingSnapshot();
                    // Names, bindings and findings may have consumed the allowance
                    // since the initial catalog check. Reserve the cells before reading.
                    catalog.CheckCellCount(budget.Items);
                    if (!CrystalDefinitionPayload.HasFormatKey(key))
                        throw CrystalDefinitionPayload.FormatKeyRequired("SavedRecordsStream");
                    ReadIndex(compound, catalog, decoded, key, budget.Remaining(), token,
                        countedFieldNames: reader.Declarations is not null).Dispose();
                } catch (Exception error) when (IsUnsupportedPart(error)) {
                    var issue = error as ReportException;
                    reader.Note(issue?.Code ?? "CRYSTAL_SAVED_CATALOG_UNSUPPORTED", "DataSourceManager", "The requested saved records could not be read.");
                }
            }
            token.ThrowIfCancellationRequested();
            var definition = reader.Finish();
            if (readiness is not null) {
                ReportInventoryInspection inspection;
                try {
                    var result = InspectDecoded(bytes, compound, input.Data, inspected, decoded, key, options.MarginTwips, settings, token,
                        options.SubstitutePrinterFonts, options.PaperTwips, options.ExpandOnDemandSubreports, children, budget);
                    inspection = new ReportInventoryInspection(Definition: result.Definition, DeclaredDatasets: [], DeclaredParameters: [],
                        Finding: Blocked(result.DataDiagnostic?.Code), SavedDataFinding: Blocked(result.SavedDataDiagnostic?.Code));
                } catch (Exception error) when (IsReadLimit(error)) {
                    // Inspection already produced a bounded definition. A catalog
                    // or print limit must not discard the searchable names.
                    inspection = new ReportInventoryInspection(Finding: Blocked("REPORT_INVENTORY_INSPECTION_LIMIT"));
                } catch (Exception error) when (IsUnsupportedPart(error) || error is InvalidDataException) {
                    inspection = new ReportInventoryInspection(Finding: Blocked((error as ReportException)?.Code ?? "CRYSTAL_DATA_UNSUPPORTED"));
                }
                readiness(inspection);
            }
            return definition;

            static ReportInventoryFinding? Blocked(string? code) =>
                code is null ? null : new ReportInventoryFinding(code, ReportInventoryStatus.Blocked);

            bool InspectStreams(CrystalDefinitionReader scope, byte[] data, string prefix, HashSet<string>? childScopes = null) {
                bool checkingDirectory = true;
                try {
                    CrystalSavedDirectory directory;
                    try {
                        directory = DecodeSavedCatalog(compound, data, ref inspected, ref decoded, key, budget.Remaining(),
                            token, allowUnsupportedLayout: true, prefix, scope);
                    } catch (Exception error) when (IsUnsupportedPart(error) || error is InvalidDataException) {
                        var failure = new ReportException((error as ReportException)?.Code ?? "CRYSTAL_SAVED_CATALOG_UNSUPPORTED",
                            prefix + "DataSourceManager", "The saved record directory could not be read.");
                        directory = new CrystalSavedDirectory(true, null, failure, BlocksLoad: true);
                    }
                    scope.SetDirectory(directory);
                    checkingDirectory = directory.Present;
                    scope.CheckStreams(compound, ref decoded, childScopes);
                    return true;
                } catch (Exception error) when (checkingDirectory && readiness is not null && IsReadLimit(error)) {
                    // Stop here. Inventory can still use the declarations already read
                    // without spending the failed directory's allowance again.
                    const string code = "REPORT_INVENTORY_INSPECTION_LIMIT";
                    readiness(new ReportInventoryInspection(Finding: Blocked(code)) { DefinitionGaps = [code] });
                    return false;
                }
            }

            byte[] Child(int id) {
                if (!children.TryGetValue(id, out var data)) {
                    if (unreadable.TryGetValue(id, out var code))
                        throw new ReportException(code, ChildStreamPrefix(id) + "Contents", "The embedded report could not be read.");
                    try {
                        data = ReadChildDefinition(compound, id, key, settings, ref inspected, ref decoded, token);
                    } catch (Exception error) when (IsUnsupportedPart(error)) {
                        unreadable.Add(id, (error as ReportException)?.Code ?? "CRYSTAL_SUBREPORT_UNSUPPORTED");
                        throw;
                    }
                    children.Add(id, data);
                }
                return data;
            }
        });

    private static bool IsReadLimit(Exception error) => error is OfficeLimitExceededException
        or OfficeDecompressionSizeLimitException or OfficeCompoundStreamLimitExceededException;

    private static bool IsUnsupportedPart(Exception error) => error is ReportException or NotSupportedException;

    private static (byte[] Data, int Records) ReadRootDefinition(OfficeCompoundFileReader.ReadSession compound,
        byte[]? key, LegacyImportLimits settings, CancellationToken token) {
        int count = 0;
        using var contents = OpenRootStream(compound, "Contents");
        byte[] data = CrystalDefinitionPayload.Read(contents, settings, key, token, ref count);
        return (data, count);
    }

    private static ReportException MissingSnapshot() =>
        new("CRYSTAL_SAVED_DATA_MISSING", "DataSourceManager", "The report has no saved records.");

    private static DataTable ReadSnapshot(OfficeCompoundFileReader.ReadSession compound, byte[] data, ref int inspected,
        int decoded, byte[]? key, LegacyImportLimits settings, CancellationToken token) {
        var (catalog, used, _) = ReadSavedCatalog(compound, data, ref inspected, key, settings, token, bytesAlreadyDecoded: decoded);
        if (catalog is null) throw MissingSnapshot();
        return ReadIndex(compound, catalog, used, key, settings, token);
    }
}
