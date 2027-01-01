using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReport {
    /// <summary>Reads the report's declarations and layout without compiling it. Set <see cref="CrystalReportLoadOptions.UseSavedData"/> to request the stored root rows.</summary>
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
        LegacyImportLimits limits, CancellationToken token) =>
        ReadFromCompound(bytes, limits, "crystal-report-definition", token, (compound, settings) => {
            var key = options.FormatKey;
            var input = ReadRootDefinition(compound, key, settings, token);
            int inspected = input.Records;
            int decoded = input.Data.Length;
            var budget = new CrystalDefinitionBudget(settings);
            var reader = new CrystalDefinitionReader(budget, token, "");
            reader.Read(input.Data);
            var children = new Dictionary<int, byte[]>();
            var definitions = new Dictionary<int, CrystalReportDefinition>();
            var scopes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (reader.HasSubreports) {
                try {
                    var invocations = CrystalSubreportReader.Read(input.Data, Child, settings, token);
                    foreach (var invocation in invocations) {
                        token.ThrowIfCancellationRequested();
                        if (!definitions.TryGetValue(invocation.Subdocument, out var child)) {
                            string prefix = ChildStreamPrefix(invocation.Subdocument);
                            var childReader = new CrystalDefinitionReader(budget, token, prefix);
                            childReader.Read(Child(invocation.Subdocument), invocation);
                            childReader.CheckStreams(compound);
                            scopes.Add(prefix);
                            child = childReader.Finish();
                            definitions.Add(invocation.Subdocument, child);
                            reader.IncludeFindings(child.Findings);
                        }
                        reader.AddChild(new CrystalSubreport(invocation, child));
                    }
                } catch (Exception error) when (IsUnsupportedPart(error)) {
                    reader.Note("CRYSTAL_SUBREPORT_UNSUPPORTED", "Contents", "The embedded report or its parameter links could not be fully read.");
                }
            }

            DataTable? rows = null;
            if (options.UseSavedData) {
                try {
                    rows = ReadSnapshot(compound, input.Data, ref inspected, decoded, key, settings, token);
                } catch (Exception error) when (IsUnsupportedPart(error)) {
                    var issue = error as ReportException;
                    reader.Note(issue?.Code ?? "CRYSTAL_SAVED_CATALOG_UNSUPPORTED", "DataSourceManager", "The requested saved records could not be read.");
                }
            }
            reader.CheckStreams(compound, scopes, rows is not null);
            token.ThrowIfCancellationRequested();
            return reader.Finish(rows);

            byte[] Child(int id) {
                if (!children.TryGetValue(id, out var data)) {
                    data = ReadChildDefinition(compound, id, key, settings, ref inspected, ref decoded, token);
                    children.Add(id, data);
                }
                return data;
            }
        });

    private static bool IsUnsupportedPart(Exception error) => error is ReportException or NotSupportedException;

    private static (byte[] Data, int Records) ReadRootDefinition(OfficeCompoundFileReader.ReadSession compound,
        byte[]? key, LegacyImportLimits settings, CancellationToken token) {
        int count = 0;
        using var contents = OpenRootStream(compound, "Contents");
        byte[] data = CrystalDefinitionPayload.Read(contents, settings, key, token, ref count);
        return (data, count);
    }

    private static DataTable ReadSnapshot(OfficeCompoundFileReader.ReadSession compound, byte[] data, ref int inspected,
        int decoded, byte[]? key, LegacyImportLimits settings, CancellationToken token) {
        var (catalog, used, _) = ReadSavedCatalog(compound, data, ref inspected, key, settings, token, bytesAlreadyDecoded: decoded);
        if (catalog is null) throw new ReportException("CRYSTAL_SAVED_DATA_MISSING", "DataSourceManager", "The report has no saved records.");
        return ReadIndex(compound, catalog, used, key, settings, token);
    }
}
