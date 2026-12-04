using System.Data;
using System.Globalization;
using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Reporting.Exchange;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Provides inert inspection of native Crystal report candidates.</summary>
public static partial class CrystalReportImport {
    /// <summary>Inspects the compound container of a Crystal report candidate.</summary>
    /// <remarks>This operation reads directory metadata and the plaintext definition header.</remarks>
    public static CrystalReportContainer InspectContainer(string path, OfficeLegacyImportLimits? limits = null,
        CancellationToken cancellationToken = default) {
        using var source = File.OpenRead(path);
        return InspectContainer(source, limits, cancellationToken);
    }

    /// <summary>Inspects from the stream's current position and leaves the caller's stream open.</summary>
    public static CrystalReportContainer InspectContainer(Stream source, OfficeLegacyImportLimits? limits = null,
        CancellationToken cancellationToken = default) {
        OfficeLegacyImportLimits settings = limits?.Clone() ?? new OfficeLegacyImportLimits();
        byte[] bytes = OfficeLegacyImportBuffer.ReadAll(source, settings, cancellationToken);
        using var container = new MemoryStream(bytes, writable: false);
        try {
            if (!OfficeCompoundFileReader.TryInspectDirectory(container, settings.MaxInputBytes,
                    settings.MaxCompoundStreams, cancellationToken, out var entries, out var error,
                    preserveResourceLimits: true)) {
                throw new InvalidDataException(error ?? "The input is not a readable compound report container.");
            }

            var streams = entries.Where(entry => entry.IsStream && !entry.IsFallback)
                .Select(entry => new CrystalContainerStream(entry.Path, checked((long)entry.Size))).ToArray();
            var contents = streams.FirstOrDefault(entry => string.Equals(entry.Path, "Contents", StringComparison.OrdinalIgnoreCase));
            CrystalDefinitionEnvelope? envelope = contents is null ? null : ReadDefinitionEnvelope(container, contents, settings, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return new CrystalReportContainer(GetSha256(bytes), streams, envelope);
        } catch (OfficeCompoundStreamLimitExceededException exception) {
            throw new OfficeInspectionResourceLimitException("crystal-report-container", exception.LimitName,
                exception.MaximumValue, exception);
        }
    }

    internal static byte[] ReadDefinitionPayload(Stream source, byte[]? formatKey,
        OfficeLegacyImportLimits? limits = null, CancellationToken cancellationToken = default) =>
        ReadFromCompound(source, limits, "crystal-report-definition", cancellationToken, (compound, settings) => {
            using Stream definition = OpenRootStream(compound, "Contents");
            int inspectedRecords = 0;
            return CrystalDefinitionPayload.Read(definition, settings, formatKey, cancellationToken, ref inspectedRecords);
        });

    internal static DataTable ReadSavedData(Stream source, byte[] formatKey,
        OfficeLegacyImportLimits? limits = null, CancellationToken cancellationToken = default) =>
        ReadFromCompound(source, limits, "crystal-saved-data", cancellationToken, (compound, settings) => {
            var input = ReadDefinitionAndCatalog(compound, formatKey, settings, cancellationToken);
            return ReadIndex(compound, input.Catalog, input.DecodedBytes, formatKey, settings, cancellationToken);
        });

    internal static IReadOnlyList<CrystalSubreportInvocation> ReadSubreportLinks(Stream source, byte[] formatKey,
        OfficeLegacyImportLimits? limits = null, CancellationToken cancellationToken = default) =>
        ReadSubreports(source, formatKey, limits, cancellationToken, CrystalSubreportReader.Read);

    internal static ReportLinkedDataPlan ReadLinkedDataPlan(Stream source, byte[] formatKey,
        OfficeLegacyImportLimits? limits = null, CancellationToken cancellationToken = default) =>
        ReadSubreports(source, formatKey, limits, cancellationToken, CrystalSubreportReader.ReadLinkedData);

    internal static ReportLinkedDataPlan ReadLinkedDataExchange(string document) =>
        ReportLinkedDataExchange.ReadWithExpressions(document, CrystalDetailLinkExpression.ReadExchange);

    private static TResult ReadSubreports<TResult>(Stream source, byte[] formatKey, OfficeLegacyImportLimits? limits,
        CancellationToken cancellationToken, Func<byte[], Func<int, byte[]>, OfficeLegacyImportLimits, CancellationToken, TResult> read) =>
        ReadFromCompound(source, limits, "crystal-subreport-links", cancellationToken, (compound, settings) => {
            int inspectedRecords = 0;
            using Stream contents = OpenRootStream(compound, "Contents");
            byte[] definition = CrystalDefinitionPayload.Read(contents, settings, formatKey, cancellationToken, ref inspectedRecords);
            int remainingBytes = settings.MaxResourceBytes - definition.Length;
            return read(definition, subdocument => {
                string path = "Subdocument " + subdocument.ToString(CultureInfo.InvariantCulture) + "/Contents";
                var matches = compound.Entries.Where(entry => entry.IsStream && !entry.IsFallback
                    && string.Equals(entry.Path, path, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
                if (matches.Length == 0) {
                    throw new ReportException("CRYSTAL_SUBREPORT_MISSING", path, "The referenced subreport definition is missing.");
                }
                if (matches.Length > 1) {
                    throw new ReportException("CRYSTAL_SUBREPORT_UNSUPPORTED", path, "The referenced subreport definition is ambiguous.");
                }
                using Stream child = compound.OpenStream(matches[0].Path);
                byte[] logical = CrystalDefinitionPayload.Read(child, settings, formatKey, cancellationToken, ref inspectedRecords,
                    remainingBytes: remainingBytes);
                remainingBytes -= logical.Length;
                return logical;
            }, settings, cancellationToken);
        });

    internal static (ReportDefinition Definition, DataTable? SavedData) LoadReport(Stream source, byte[] formatKey,
        bool useSavedData, int defaultPrintMarginTwips, OfficeLegacyImportLimits? limits = null,
        CancellationToken cancellationToken = default, bool usePortablePrinterFonts = false) =>
        ReadFromCompound(source, limits, "crystal-report-definition", cancellationToken, (compound, settings) => {
            int inspectedRecords = 0;
            using Stream contents = OpenRootStream(compound, "Contents");
            byte[] data = CrystalDefinitionPayload.Read(contents, settings, formatKey, cancellationToken, ref inspectedRecords);
            var (catalog, decodedBytes, _) = ReadSavedCatalog(compound, data, ref inspectedRecords, formatKey, settings, cancellationToken,
                allowUnsupportedLayout: !useSavedData);
            var report = CompileReport(compound, data, catalog, decodedBytes, inspectedRecords, formatKey, useSavedData,
                defaultPrintMarginTwips, settings, cancellationToken, usePortablePrinterFonts);
            return (report.Definition, report.SavedData);
        });

    private static (CrystalSavedIndexCatalog? Catalog, int DecodedBytes, ReportException? Diagnostic) ReadSavedCatalog(
        OfficeCompoundFileReader.ReadSession compound, byte[] data, ref int inspectedRecords, byte[]? formatKey,
        OfficeLegacyImportLimits settings, CancellationToken cancellationToken, bool allowUnsupportedLayout = false) {
        using Stream? manager = TryOpenRootStream(compound, "DataSourceManager", indexed: true);
        if (manager is null) return (null, data.Length, null);

        byte[] metadata = CrystalDefinitionPayload.Read(manager, settings, formatKey, cancellationToken, ref inspectedRecords,
            schema: 0x0701, remainingBytes: settings.MaxResourceBytes - data.Length);
        int decodedBytes = data.Length + metadata.Length;
        try {
            return (CrystalSavedIndexCatalog.Read(data, metadata, settings, cancellationToken), decodedBytes, null);
        } catch (NotSupportedException exception) when (allowUnsupportedLayout) {
            // Explicit application rows can be bound from Contents when only the saved layout is outside the profile.
            CrystalSavedIndexCatalog.ValidateUnsupportedLayout(metadata, settings, cancellationToken);
            return (null, decodedBytes, new ReportException("CRYSTAL_SAVED_CATALOG_UNSUPPORTED", "DataSourceManager", exception.Message, exception));
        }
    }

    private static CrystalReportCompilation CompileReport(OfficeCompoundFileReader.ReadSession compound, byte[] data,
        CrystalSavedIndexCatalog? catalog, int decodedBytes, int inspectedRecords, byte[]? formatKey, bool useSavedData, int defaultPrintMarginTwips,
        OfficeLegacyImportLimits settings, CancellationToken cancellationToken, bool usePortablePrinterFonts) {
        if (catalog is null && useSavedData) {
            throw new ReportException("CRYSTAL_SAVED_DATA_MISSING", "DataSourceManager", "The report has no saved records.");
        }

        IReadOnlyList<CrystalDatabaseField> fields = catalog is null
            ? CrystalDatabaseField.ReadPushedFields(data, settings, cancellationToken)
            : catalog.Fields;
        using Stream? prompts = TryOpenRootStream(compound, "PromptManager");
        var compiled = CrystalReportProgram.Read(data, fields, prompts?.Length ?? 0, settings, cancellationToken);
        if (useSavedData && compiled.RecordSelectionUsesParameters) {
            throw new ReportException("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", "Record Selection",
                "Supply fresh application rows when binding a Crystal record selection parameter.");
        }
        if (useSavedData && compiled.CommandUsesParameters) {
            var (parameters, parameterBytes) = ReadCapturedParameters(compound, compiled, formatKey, settings,
                catalog!.StreamId, inspectedRecords, decodedBytes, cancellationToken);
            compiled = compiled with { Parameters = parameters };
            decodedBytes += parameterBytes;
        }

        ReportDefinition definition;
        var resources = new CrystalPrintResources(compound, settings, decodedBytes, cancellationToken);
        try {
            definition = CrystalLayoutReader.Read(data, fields, compiled, resources, defaultPrintMarginTwips, settings, cancellationToken,
                usePortablePrinterFonts);
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException
            or ReportException { Code: "CRYSTAL_PRINT_UNSUPPORTED" }) {
            string code = exception is InvalidDataException ? "CRYSTAL_PRINT_INVALID" : "CRYSTAL_PRINT_UNSUPPORTED";
            var printDiagnostic = new ReportException(code, "Contents", exception.Message, exception);
            definition = new ReportDefinition("Crystal-Classic-Records", new[] { compiled.Dataset }, Array.Empty<ReportSection>(),
                CultureInfo.GetCultureInfo("en-US"), printDiagnostic, compiled.Parameters);
        }

        var saved = useSavedData
            ? ReadIndex(compound, catalog!, decodedBytes + resources.BytesRead, formatKey!, settings, cancellationToken)
            : null;
        return new CrystalReportCompilation(definition, saved, compiled.RecordSelectionUsesParameters, compiled.CommandUsesParameters);
    }

    private readonly record struct CrystalReportCompilation(ReportDefinition Definition, DataTable? SavedData,
        bool RecordSelectionUsesParameters, bool CommandUsesParameters);

    private static (IReadOnlyList<ReportParameter> Parameters, int Length) ReadCapturedParameters(
        OfficeCompoundFileReader.ReadSession compound, CrystalCompiledDefinition compiled, byte[]? formatKey,
        OfficeLegacyImportLimits settings, int savedRowsId, int inspectedRecords, int decodedBytes, CancellationToken token) {
        try {
            string? catalog = FindRootStreamPath(compound, "DataSourceManager", indexed: true);
            // Numeric captures use a catalog three slots before the saved rows. The single text command uses two.
            bool stringCommandProfile = MatchesSavedCatalogSlot(catalog, savedRowsId, 2);
            if (!stringCommandProfile && !MatchesSavedCatalogSlot(catalog, savedRowsId, 3)) {
                throw CrystalSavedReportParameters.Unsupported("The saved catalog and record stream do not use the qualified root profile.");
            }
            string? capture = FindRootStreamPath(compound, "ReportParametersStream", indexed: true);
            if (!string.Equals(capture, "ReportParametersStream 0l", StringComparison.OrdinalIgnoreCase)) {
                throw CrystalSavedReportParameters.Unsupported("The file must contain one root saved parameter stream.");
            }
            using Stream source = compound.OpenStream(capture!);
            byte[] values = CrystalDefinitionPayload.Read(source, settings, formatKey, token, ref inspectedRecords,
                remainingBytes: settings.MaxResourceBytes - decodedBytes);
            var parameters = CrystalSavedReportParameters.Read(values, compiled.Parameters, compiled.ParameterBindings, settings, token,
                stringCommandProfile);
            return (parameters, values.Length);
        } catch (Exception ex) when (ex is NotSupportedException or InvalidDataException) {
            throw CrystalSavedReportParameters.Unsupported(ex.Message, ex);
        }
    }

    private static bool MatchesSavedCatalogSlot(string? catalog, int savedRowsId, int offset) => savedRowsId >= offset &&
        string.Equals(catalog, "DataSourceManager " + (savedRowsId - offset).ToString(CultureInfo.InvariantCulture) + "l",
            StringComparison.OrdinalIgnoreCase);

    private static (byte[] Definition, CrystalSavedIndexCatalog Catalog, int DecodedBytes) ReadDefinitionAndCatalog(
        OfficeCompoundFileReader.ReadSession compound, byte[] formatKey, OfficeLegacyImportLimits settings, CancellationToken cancellationToken) {
        using Stream contents = OpenRootStream(compound, "Contents");
        int inspectedRecords = 0;
        byte[] definition = CrystalDefinitionPayload.Read(contents, settings, formatKey, cancellationToken, ref inspectedRecords);
        var (catalog, decodedBytes, _) = ReadSavedCatalog(compound, definition, ref inspectedRecords, formatKey, settings, cancellationToken);
        return (definition, catalog ?? throw new InvalidDataException("The Crystal report must have one root DataSourceManager stream."),
            decodedBytes);
    }

    private static DataTable ReadIndex(OfficeCompoundFileReader.ReadSession compound, CrystalSavedIndexCatalog catalog,
        int decodedBytes, byte[] formatKey, OfficeLegacyImportLimits settings, CancellationToken cancellationToken) {
        string indexName = "SavedRecordsStream " + catalog.StreamId.ToString(CultureInfo.InvariantCulture) + "l";
        using Stream rows = OpenRootStream(compound, indexName);
        return CrystalSavedIndex.Read(rows, catalog, formatKey, settings, decodedBytes, cancellationToken);
    }

    private static TResult ReadFromCompound<TResult>(Stream source, OfficeLegacyImportLimits? limits, string resource,
        CancellationToken cancellationToken, Func<OfficeCompoundFileReader.ReadSession, OfficeLegacyImportLimits, TResult> read) {
        OfficeLegacyImportLimits settings = limits?.Clone() ?? new OfficeLegacyImportLimits();
        byte[] bytes = OfficeLegacyImportBuffer.ReadAll(source, settings, cancellationToken);
        return ReadFromCompound(bytes, settings, resource, cancellationToken, read);
    }

    private static TResult ReadFromCompound<TResult>(byte[] bytes, OfficeLegacyImportLimits settings, string resource,
        CancellationToken cancellationToken, Func<OfficeCompoundFileReader.ReadSession, OfficeLegacyImportLimits, TResult> read) {
        using var container = new MemoryStream(bytes, writable: false);
        try {
            using var compound = new OfficeCompoundFileReader.ReadSession(container, CompoundOptions(settings),
                leaveOpen: true, cancellationToken);
            if (compound.HasInvalidDirectoryTree) throw new InvalidDataException("The Crystal report directory tree is invalid.");
            return read(compound, settings);
        } catch (OfficeCompoundStreamLimitExceededException exception) {
            throw new OfficeInspectionResourceLimitException("crystal-report-container", exception.LimitName, exception.MaximumValue, exception);
        } catch (OfficeDecompressionSizeLimitException exception) {
            throw new OfficeInspectionResourceLimitException(resource, nameof(settings.MaxResourceBytes), settings.MaxResourceBytes, exception);
        }
    }

    private static Stream OpenRootStream(OfficeCompoundFileReader.ReadSession compound, string name) =>
        TryOpenRootStream(compound, name)
            ?? throw new InvalidDataException($"The Crystal report must have one root {name} stream.");

    private static Stream? TryOpenRootStream(OfficeCompoundFileReader.ReadSession compound, string name, bool indexed = false) =>
        FindRootStreamPath(compound, name, indexed) is { } path ? compound.OpenStream(path) : null;

    private static string? FindRootStreamPath(OfficeCompoundFileReader.ReadSession compound, string name, bool indexed = false) {
        var matches = compound.Entries.Where(entry => entry.IsStream && !entry.IsFallback && entry.Path.IndexOf('/') < 0
            && (indexed ? entry.Path.StartsWith(name + " ", StringComparison.OrdinalIgnoreCase)
                : string.Equals(entry.Path, name, StringComparison.OrdinalIgnoreCase))).Take(2).ToArray();
        if (matches.Length > 1) {
            throw new InvalidDataException($"The Crystal report must have one root {name} stream.");
        }
        return matches.Length == 0 ? null : matches[0].Path;
    }

    private static CrystalDefinitionEnvelope? ReadDefinitionEnvelope(Stream container, CrystalContainerStream contents,
        OfficeLegacyImportLimits settings, CancellationToken cancellationToken) {
        container.Position = 0;
        if (!OfficeCompoundFileReader.TryOpenStream(container, CompoundOptions(settings),
                (path, _) => string.Equals(path, contents.Path, StringComparison.OrdinalIgnoreCase),
                leaveOpen: true, cancellationToken, out Stream? stream, out _, CrystalDefinitionEnvelope.MaximumPrefixLength)) {
            return null;
        }

        using (stream) {
            byte[] prefix = new byte[checked((int)stream!.Length)];
            stream.ReadExactly(prefix);
            return CrystalDefinitionEnvelope.Read(prefix, contents.Length);
        }
    }

    private static OfficeCompoundReadOptions CompoundOptions(OfficeLegacyImportLimits settings) => new(
        maxDirectoryEntries: settings.MaxCompoundStreams, maxStreamCount: settings.MaxCompoundStreams,
        maxStreamBytes: settings.MaxInputBytes, maxTotalStreamBytes: settings.MaxInputBytes, preserveResourceLimits: true);

    private static string GetSha256(byte[] bytes) {
        using var sha256 = SHA256.Create();
        return BitConverter.ToString(sha256.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
    }
}
