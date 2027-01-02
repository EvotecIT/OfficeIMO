using System.Data;
using System.Globalization;
using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Serialization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Loads and inspects Crystal Reports files. Nothing here connects to a data source.</summary>
public static partial class CrystalReport {
    /// <summary>Inspects the compound container of a Crystal report candidate.</summary>
    /// <remarks>This operation reads directory metadata and the plaintext definition header.</remarks>
    internal static CrystalReportContainer InspectContainer(string path, LegacyImportLimits? limits = null,
        CancellationToken cancellationToken = default) {
        using var source = File.OpenRead(path);
        return InspectContainer(source, limits, cancellationToken);
    }

    /// <summary>Inspects from the stream's current position and leaves the caller's stream open.</summary>
    /// <exception cref="ReportException">The input is not a readable compound report container (<c>CRYSTAL_CONTAINER_INVALID</c>).</exception>
    internal static CrystalReportContainer InspectContainer(Stream source, LegacyImportLimits? limits = null,
        CancellationToken cancellationToken = default) {
        LegacyImportLimits settings = limits?.Clone() ?? new LegacyImportLimits();
        byte[] bytes = OfficeLegacyImportBuffer.ReadAll(source, settings, cancellationToken);
        using var container = new MemoryStream(bytes, writable: false);
        try {
            if (!OfficeCompoundFileReader.TryInspectDirectory(container, settings.InputByteBudget(),
                    settings.MaxCompoundStreams, cancellationToken, out var entries, out var error,
                    preserveResourceLimits: true)) {
                throw new ReportException("CRYSTAL_CONTAINER_INVALID", "Container", error ?? "The input is not a readable compound report container.");
            }

            var streams = entries.Where(entry => entry.IsStream && !entry.IsFallback)
                .Select(entry => new CrystalContainerStream(entry.Path, checked((long)entry.Size))).ToArray();
            var contents = streams.FirstOrDefault(entry => string.Equals(entry.Path, "Contents", StringComparison.OrdinalIgnoreCase));
            CrystalDefinitionEnvelope? envelope = contents is null ? null : ReadDefinitionEnvelope(container, contents, settings, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return new CrystalReportContainer(GetSha256(bytes), streams, envelope);
        } catch (OfficeCompoundStreamLimitExceededException exception) {
            throw CompoundLimit(exception);
        } catch (InvalidDataException exception) {
            throw new ReportException("CRYSTAL_CONTAINER_INVALID", "Container", exception.Message, exception);
        }
    }

    internal static byte[] ReadDefinitionPayload(Stream source, byte[]? formatKey,
        LegacyImportLimits? limits = null, CancellationToken cancellationToken = default) =>
        ReadFromCompound(source, limits, "crystal-report-definition", cancellationToken,
            (compound, settings) => ReadRootDefinition(compound, formatKey, settings, cancellationToken).Data);

    internal static DataTable ReadSavedData(Stream source, byte[]? formatKey,
        LegacyImportLimits? limits = null, CancellationToken cancellationToken = default) =>
        ReadFromCompound(source, limits, "crystal-saved-data", cancellationToken, (compound, settings) => {
            var (data, inspected) = ReadRootDefinition(compound, formatKey, settings, cancellationToken);
            return ReadSnapshot(compound, data, ref inspected, data.Length, formatKey, settings, cancellationToken);
        });

    internal static IReadOnlyList<CrystalSubreportInvocation> ReadSubreportLinks(Stream source, byte[] formatKey,
        LegacyImportLimits? limits = null, CancellationToken cancellationToken = default) =>
        ReadSubreports(source, formatKey, limits, cancellationToken, CrystalSubreportReader.Read);

    internal static ReportLinkedDataPlan ReadLinkedDataPlan(Stream source, byte[] formatKey,
        LegacyImportLimits? limits = null, CancellationToken cancellationToken = default) =>
        ReadSubreports(source, formatKey, limits, cancellationToken, CrystalSubreportReader.ReadLinkedData);

    internal static ReportLinkedDataPlan ReadLinkedDataExchange(string document) =>
        ReportLinkedDataSerializer.ReadWithExpressions(document, CrystalLinkedRowExpression.ReadExchange);

    private static TResult ReadSubreports<TResult>(Stream source, byte[] formatKey, LegacyImportLimits? limits,
        CancellationToken cancellationToken, Func<byte[], Func<int, byte[]>, LegacyImportLimits, CancellationToken, TResult> read) =>
        ReadFromCompound(source, limits, "crystal-subreport-links", cancellationToken, (compound, settings) => {
            var (definition, inspectedRecords) = ReadRootDefinition(compound, formatKey, settings, cancellationToken);
            int decodedBytes = definition.Length;
            var children = new Dictionary<int, byte[]>();
            return read(definition, subdocument => {
                if (!children.TryGetValue(subdocument, out byte[]? child)) {
                    child = ReadChildDefinition(compound, subdocument, formatKey, settings, ref inspectedRecords, ref decodedBytes, cancellationToken);
                    children.Add(subdocument, child);
                }
                return child;
            }, settings, cancellationToken);
        });

    internal static (ReportDocument Definition, DataTable? SavedData) LoadReport(Stream source, byte[]? formatKey,
        bool useSavedData, int defaultPrintMarginTwips, LegacyImportLimits? limits = null,
        CancellationToken cancellationToken = default, bool usePortablePrinterFonts = false,
        (int Width, int Height)? defaultPaperTwips = null, bool expandOnDemandSubreports = false) =>
        ReadFromCompound(source, limits, "crystal-report-definition", cancellationToken, (compound, settings) => {
            var (data, inspectedRecords) = ReadRootDefinition(compound, formatKey, settings, cancellationToken);
            var (catalog, decodedBytes, _) = ReadSavedCatalog(compound, data, ref inspectedRecords, formatKey, settings, cancellationToken,
                allowUnsupportedLayout: !useSavedData);
            var report = CompileReport(compound, data, catalog, decodedBytes, inspectedRecords, formatKey, useSavedData,
                defaultPrintMarginTwips, settings, cancellationToken, usePortablePrinterFonts, defaultPaperTwips: defaultPaperTwips,
                expandOnDemandSubreports: expandOnDemandSubreports);
            return (report.Definition, report.SavedData);
        });

    private static (CrystalSavedIndexCatalog? Catalog, int DecodedBytes, ReportException? Diagnostic) ReadSavedCatalog(
        OfficeCompoundFileReader.ReadSession compound, byte[] data, ref int inspectedRecords, byte[]? formatKey,
        LegacyImportLimits settings, CancellationToken cancellationToken, bool allowUnsupportedLayout = false,
        string prefix = "", int? bytesAlreadyDecoded = null, CrystalDefinitionBudget? inspection = null) {
        int decodedBytes = bytesAlreadyDecoded ?? data.Length;
        var directory = inspection?.SavedDirectories?.TryGetValue(prefix, out var cached) == true
            ? cached : DecodeSavedCatalog(compound, data, ref inspectedRecords, ref decodedBytes, formatKey, settings,
                cancellationToken, allowUnsupportedLayout, prefix);
        if (directory.BlocksLoad) throw directory.Diagnostic!;
        return (directory.Index, decodedBytes, directory.Diagnostic);
    }

    private static CrystalSavedDirectory DecodeSavedCatalog(OfficeCompoundFileReader.ReadSession compound, byte[] data,
        ref int inspectedRecords, ref int decodedBytes, byte[]? formatKey, LegacyImportLimits settings,
        CancellationToken cancellationToken, bool allowUnsupportedLayout, string prefix, CrystalDefinitionReader? reader = null) {
        string? path = FindDefinitionStreamPath(compound, "DataSourceManager", indexed: true, prefix: prefix);
        if (path is null) return default;
        if (reader is not null && !CrystalDefinitionReader.Indexed(path.Substring(prefix.Length), "DataSourceManager "))
            throw new NotSupportedException("Unrecognized Crystal saved directory name.");
        using var manager = compound.OpenStream(path);
        byte[] metadata;
        int charged = 0;
        try {
            metadata = CrystalDefinitionPayload.Read(manager, settings, formatKey, cancellationToken, ref inspectedRecords, out charged,
                schema: 0x0701, remainingBytes: settings.ResourceByteBudget() - decodedBytes,
                location: prefix + "DataSourceManager");
        } finally {
            decodedBytes += charged;
        }
        try {
            var catalog = CrystalSavedIndexCatalog.ReadOptional(data, metadata, settings, cancellationToken,
                reader?.Declarations, reader is null ? null : reader.UnknownDirectoryPart);
            return new CrystalSavedDirectory(true, catalog);
        } catch (NotSupportedException exception) when (allowUnsupportedLayout) {
            // Explicit application rows can be bound from Contents when only the saved layout is outside the profile.
            CrystalSavedIndexCatalog.ValidateUnsupportedLayout(data, metadata, settings, cancellationToken);
            return new CrystalSavedDirectory(true, null,
                new ReportException("CRYSTAL_SAVED_CATALOG_UNSUPPORTED", prefix + "DataSourceManager", exception.Message, exception));
        }
    }

    private static CrystalReportCompilation CompileReport(OfficeCompoundFileReader.ReadSession compound, byte[] data,
        CrystalSavedIndexCatalog? catalog, int decodedBytes, int inspectedRecords, byte[]? formatKey, bool useSavedData, int defaultPrintMarginTwips,
        LegacyImportLimits settings, CancellationToken cancellationToken, bool usePortablePrinterFonts,
        CrystalSubreportInvocation? invocation = null, ReportDataset? childInput = null, bool embeddedPlacement = false,
        (int Width, int Height)? defaultPaperTwips = null, CrystalPrintResources.PixelBudget? pixels = null,
        bool expandOnDemandSubreports = false, Dictionary<int, byte[]>? decodedChildren = null,
        CrystalDefinitionBudget? inspection = null) {
        string prefix = invocation is null ? string.Empty : ChildStreamPrefix(invocation.Subdocument);
        // A report without saved records cannot be fixed by a key, so the missing data is reported first.
        if (catalog is null && useSavedData) {
            throw new ReportException("CRYSTAL_SAVED_DATA_MISSING", prefix + "DataSourceManager", "The report has no saved records.");
        }
        if (useSavedData && !CrystalDefinitionPayload.HasFormatKey(formatKey)) {
            throw CrystalDefinitionPayload.FormatKeyRequired(prefix + "SavedRecordsStream");
        }

        IReadOnlyList<CrystalSubreportInvocation>? rootInvocations = null;
        ReportLinkedDataPlan? linkedData = null;
        Func<ReportLinkedDataPlan>? expandLinks = null;
        var childDefinitions = decodedChildren ?? new Dictionary<int, byte[]>();
        Func<IReadOnlyList<CrystalSubreportInvocation>>? loadRootInvocations = invocation is null ? ReadRootInvocations : null;
        IReadOnlyList<CrystalDatabaseField> fields = catalog is null
            ? CrystalDatabaseField.ReadPushedFields(data, settings, cancellationToken, loadRootInvocations)
            : catalog.Fields;
        string? promptPath = FindDefinitionStreamPath(compound, "PromptManager", prefix: prefix);
        using Stream? prompts = promptPath is null ? null : compound.OpenStream(promptPath);
        var cache = inspection?.Resources(prefix);
        CrystalReportProperties? properties = cache?.Summary;
        int propertyBytes = 0;
        var compiled = CrystalReportProgram.Read(data, fields, prompts?.Length, settings, cancellationToken, invocation,
            loadRootInvocations, ReadProperties);
        if (childInput is not null) {
            var bindings = BindChildInput(data, fields, childInput, settings, cancellationToken);
            compiled = compiled with { Dataset = compiled.Dataset with { Fields = bindings } };
        }
        // Inspection and saved execution must agree about computations that
        // need the original input rows. A saved snapshot can omit filtered rows.
        bool capturedSelection = compiled.RecordSelectionUsesParameters && invocation is null
            && compiled.Parameters.Count == 1 && compiled.Dataset.Execution?.Selection is ReportRecordSelection.NumberAtLeastParameter;
        ReportException? refresh = compiled.HasProcedureGroups
            ? new ReportException("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", "Contents",
                "Supply application rows and parameters for this procedure report.")
            : compiled.SelectionRequiresRefresh ? FreshSelectionRequired()
            : compiled.RecordSelectionUsesParameters && !capturedSelection
                ? new ReportException("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", "Record Selection",
                    "Supply fresh application rows when binding a Crystal record selection parameter.")
            : compiled.Dataset.Execution?.HasReadPass == true
                ? new ReportException("CRYSTAL_SAVED_READ_PASS_REFRESH_REQUIRED", "Contents",
                    "Supply fresh application rows in source order for a Crystal read-pass accumulator.")
            : null;
        if (useSavedData && refresh is not null) throw refresh;
        // Display-only prompts can default to a stored pair. Keep caller binding available
        // when there is no such capture. Query inputs take the mandatory validation path.
        bool displayPair = useSavedData && invocation is null && rootInvocations is null
            && !compiled.CommandUsesParameters && !compiled.RecordSelectionUsesParameters
            && CrystalSavedReportParameters.IsDisplayPair(compiled.Parameters);
        if (useSavedData && (compiled.CommandUsesParameters || capturedSelection || displayPair)) {
            if (invocation is not null) {
                throw CrystalSavedReportParameters.Unsupported("The embedded report's saved command parameters have no qualified capture.");
            }
            var (parameters, parameterBytes) = ReadCapturedParameters(compound, compiled, formatKey, settings,
                catalog!.StreamId, ref inspectedRecords, decodedBytes, cancellationToken, rootInvocations, displayPair);
            compiled = compiled with { Parameters = parameters };
            decodedBytes += parameterBytes;
        }

        ReportDocument definition;
        bool hasChildren = rootInvocations is { Count: > 0 };
        // Reserve the root saved rows before reading optional placement and child data.
        int savedReservation = hasChildren && useSavedData
            ? CrystalSavedIndex.ReserveDecodedBytes(catalog!, decodedBytes, settings.ResourceByteBudget(), cancellationToken) : 0;
        int bytesBeforePrint = decodedBytes + savedReservation;
        var resources = new CrystalPrintResources(compound, settings, bytesBeforePrint, cancellationToken, prefix,
            pixels ?? inspection?.Pixels, properties, cache);
        var savedChildren = new Dictionary<int, DataTable>();
        int childPrintBytes = 0;
        try {
            if (compiled.SharedNumber is { Role: SharedNumberRole.Update } && !embeddedPlacement) {
                throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", "Contents", "The shared total requires its parent report.");
            }
            if (expandLinks is not null) {
                try {
                    linkedData = expandLinks();
                } catch (ReportException error) when (error.Code != CrystalDefinitionPayload.FormatKeyRequiredCode) {
                    throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", error.Location, error.Message, error);
                }
            }
            if (rootInvocations?.FirstOrDefault(item => (item.IsOnDemand && !expandOnDemandSubreports)
                || (item.Links.Count == 0 && (linkedData is not null
                || item.Site.Band is not (ReportBandKind.ReportHeader or ReportBandKind.PageHeader or ReportBandKind.ReportFooter)))) is { } unlinked) {
                string kind = unlinked.IsOnDemand ? "on-demand subreport" : "unlinked subreport";
                throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", "Contents",
                    $"The native print profile does not yet support the {kind} '{unlinked.Site.ObjectName}' in section '{unlinked.Site.SectionName}'.");
            }
            CrystalPositionedSubreports? positionedSubreports = null;
            if (rootInvocations is { Count: > 0 }) {
                var location = rootInvocations[0].Site;
                if (location.Band is not (ReportBandKind.ReportHeader or ReportBandKind.PageHeader or ReportBandKind.Detail or ReportBandKind.ReportFooter)) {
                    throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", "Contents",
                        $"Placing the linked subreport '{location.ObjectName}' in section '{location.SectionName}' is outside the supported native report profile.");
                }
                positionedSubreports = new CrystalPositionedSubreports(linkedData, rootInvocations, CompilePositionedChild, savedChildren);
            }
            definition = CrystalLayoutReader.Read(data, fields, compiled, resources, defaultPrintMarginTwips, settings, cancellationToken,
                usePortablePrinterFonts, subreport: invocation is not null, positionedSubreports: positionedSubreports,
                embeddedBand: embeddedPlacement ? invocation!.Site.Band : null, defaultPaperTwips: defaultPaperTwips);
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException
            or ReportException { Code: "CRYSTAL_PRINT_UNSUPPORTED" or "CRYSTAL_PRINT_INVALID" or "CRYSTAL_PRINT_LIMIT" }
            or OfficeLimitExceededException { LimitName: nameof(LegacyImportLimits.MaxTextCharacters) }
            || (hasChildren && exception is OfficeLimitExceededException)) {
            DisposeSavedChildren();
            string code = exception switch {
                InvalidDataException => "CRYSTAL_PRINT_INVALID",
                OfficeLimitExceededException => "CRYSTAL_PRINT_LIMIT",
                ReportException report => report.Code,
                _ => "CRYSTAL_PRINT_UNSUPPORTED"
            };
            var printDiagnostic = new ReportException(code, prefix + "Contents", exception.Message, exception);
            definition = new ReportDocument("Crystal-Classic-Records", new[] { compiled.Dataset }, Array.Empty<ReportSection>(),
                CultureInfo.GetCultureInfo("en-US"), printDiagnostic, compiled.Parameters);
        } catch {
            DisposeSavedChildren();
            throw;
        }

        try {
            var saved = useSavedData
                ? ReadIndex(compound, catalog!, decodedBytes + resources.BytesRead + childPrintBytes, formatKey, settings, cancellationToken, prefix)
                : null;
            return new CrystalReportCompilation(definition, saved, compiled.RecordSelectionUsesParameters, compiled.CommandUsesParameters,
                propertyBytes + resources.BytesRead + childPrintBytes, compiled.SharedNumber, refresh);
        } catch {
            DisposeSavedChildren();
            throw;
        }

        CrystalReportProperties ReadProperties() {
            if (properties is not null) return properties;
            var metadata = new CrystalPrintResources(compound, settings, decodedBytes, cancellationToken, prefix, cache: cache);
            properties = metadata.ReadProperties();
            propertyBytes = metadata.BytesRead;
            decodedBytes += propertyBytes;
            return properties;
        }

        void DisposeSavedChildren() {
            foreach (var rows in savedChildren.Values) rows.Dispose();
            savedChildren.Clear();
        }

        IReadOnlyList<CrystalSubreportInvocation> ReadRootInvocations() {
            if (rootInvocations is not null) return rootInvocations;
            try {
                var compileLinks = CrystalSubreportReader.ReadRootData(data, id => {
                    if (!childDefinitions.TryGetValue(id, out byte[]? child)) {
                        child = ReadChildDefinition(compound, id, formatKey, settings,
                            ref inspectedRecords, ref decodedBytes, cancellationToken);
                        childDefinitions.Add(id, child);
                    }
                    return child;
                }, settings, cancellationToken, out var invocations, expandOnDemandSubreports);
                // Keep mandatory link checks in the data reader. A bad optional
                // child can block only presentation, even when expansion is on.
                if (expandOnDemandSubreports && invocations.Any(item => item.IsOnDemand && item.Links.Count != 0))
                    expandLinks = compileLinks;
                else
                    linkedData = compileLinks?.Invoke();
                rootInvocations = invocations;
                return invocations;
            } catch (ReportException exception) when (exception.Code != CrystalDefinitionPayload.FormatKeyRequiredCode) {
                throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", exception.Location, exception.Message, exception);
            } catch (NotSupportedException exception) {
                throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", "Contents", exception.Message, exception);
            }
        }

        (ReportDocument Definition, ReportLinkedNumber? Number) CompilePositionedChild(CrystalSubreportInvocation child, ReportDataset? input, ReportSection parentSection) {
            int beforeChild = bytesBeforePrint + resources.BytesRead + childPrintBytes;
            bool childUsesSavedData = input is null && useSavedData;
            try {
                var childDefinition = childDefinitions[child.Subdocument];
                CrystalSavedIndexCatalog? childCatalog = null;
                int childDecodedBytes = beforeChild;
                int childSavedBytes = 0;
                if (input is null) {
                    (childCatalog, childDecodedBytes, _) = ReadSavedCatalog(compound, childDefinition, ref inspectedRecords,
                        formatKey, settings, cancellationToken, allowUnsupportedLayout: !childUsesSavedData,
                        prefix: ChildStreamPrefix(child.Subdocument), bytesAlreadyDecoded: beforeChild, inspection: inspection);
                    if (childUsesSavedData && childCatalog is not null) {
                        childSavedBytes = CrystalSavedIndex.ReserveDecodedBytes(childCatalog, childDecodedBytes,
                            settings.ResourceByteBudget(), cancellationToken);
                    }
                }
                (int Width, int Height)? childPaper = child.Site.Band == ReportBandKind.PageHeader
                    ? (checked((int)Math.Round(parentSection.Width * 20)), checked((int)Math.Round(parentSection.Height * 20))) : null;
                var result = CompileReport(compound, childDefinition, childCatalog,
                    childDecodedBytes, inspectedRecords, formatKey, childUsesSavedData,
                    defaultPrintMarginTwips, settings, cancellationToken, usePortablePrinterFonts, child, input,
                    embeddedPlacement: true, defaultPaperTwips: childPaper, pixels: resources.Pixels, inspection: inspection);
                if (input is null) refresh ??= result.RefreshRequired;
                if (result.SavedData is { } rows) savedChildren.Add(child.Subdocument, rows);
                childPrintBytes += childDecodedBytes - beforeChild + result.PrintResourceBytes + childSavedBytes;
                // A child that cannot print blocks the parent's presentation; the parent keeps its tabular compile.
                if (result.Definition.PrintDiagnostic is { } blocked) throw blocked;
                if (compiled.SharedNumber is null && result.SharedNumber is null) return (result.Definition, null);
                if (compiled.SharedNumber is not { Role: SharedNumberRole.Reset } reset
                    || result.SharedNumber is not { Role: SharedNumberRole.Update } update
                    || !string.Equals(reset.Symbol, update.Symbol, StringComparison.OrdinalIgnoreCase)) {
                    throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", child.Site.ObjectName,
                        "The child and parent must use the same shared number.");
                }
                return (result.Definition, new ReportLinkedNumber(reset.Initialize, update.Advance));
            } catch (OfficeDecompressionSizeLimitException exception) {
                throw OfficeInspectionLimit.Exceeded("crystal-subreport-definition",
                    nameof(settings.MaxResourceBytes), settings.ResourceByteBudget(), exception);
            } catch (ReportException exception) when (exception.Code != CrystalDefinitionPayload.FormatKeyRequiredCode) {
                string code = exception.Code is "CRYSTAL_PRINT_INVALID" or "CRYSTAL_PRINT_LIMIT" ? exception.Code : "CRYSTAL_PRINT_UNSUPPORTED";
                throw new ReportException(code, child.Site.ObjectName, exception.Message, exception);
            }
        }
    }

    private readonly record struct CrystalReportCompilation(ReportDocument Definition, DataTable? SavedData,
        bool RecordSelectionUsesParameters, bool CommandUsesParameters, int PrintResourceBytes, CrystalSharedNumberExpression? SharedNumber,
        ReportException? RefreshRequired);

    private static ReportException FreshSelectionRequired() => new("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", "Record Selection",
        "Supply fresh application rows when the record selection depends on host values or random samples.");

    private static (IReadOnlyList<ReportParameter> Parameters, int Length) ReadCapturedParameters(
        OfficeCompoundFileReader.ReadSession compound, CrystalCompiledDefinition compiled, byte[]? formatKey,
        LegacyImportLimits settings, int savedRowsId, ref int inspectedRecords, int decodedBytes, CancellationToken token,
        IReadOnlyList<CrystalSubreportInvocation>? rootInvocations, bool displayPair) {
        try {
            string? catalog = FindDefinitionStreamPath(compound, "DataSourceManager", indexed: true);
            bool twoSlotCatalog = MatchesSavedCatalogSlot(catalog, savedRowsId, 2);
            if (displayPair && !twoSlotCatalog) return (compiled.Parameters, 0);
            bool singleCommandProfile = !displayPair && twoSlotCatalog;
            if (!displayPair && !singleCommandProfile && !MatchesSavedCatalogSlot(catalog, savedRowsId, 3)) {
                throw CrystalSavedReportParameters.Unsupported("The saved catalog and record stream do not use the qualified root profile.");
            }
            string? capture = FindDefinitionStreamPath(compound, "ReportParametersStream", indexed: true);
            if (displayPair && capture is null) return (compiled.Parameters, 0);
            if (!string.Equals(capture, "ReportParametersStream 0l", StringComparison.OrdinalIgnoreCase)) {
                throw CrystalSavedReportParameters.Unsupported("The file must contain one root saved parameter stream.");
            }
            using Stream source = compound.OpenStream(capture!);
            byte[] values = CrystalDefinitionPayload.Read(source, settings, formatKey, token, ref inspectedRecords,
                remainingBytes: settings.ResourceByteBudget() - decodedBytes, location: capture!);
            var emptyChildScopes = rootInvocations?.Select(item => item.Subdocument).Distinct().ToArray();
            var parameters = CrystalSavedReportParameters.Read(values, compiled.Parameters, compiled.ParameterBindings, settings, token,
                singleCommandProfile, emptyChildScopes, fixedSelection: compiled.Dataset.Execution?.Selection as ReportRecordSelection.NumberAtLeastParameter,
                invocations: rootInvocations, displayPair: displayPair);
            return (parameters, values.Length);
        } catch (Exception ex) when (ex is NotSupportedException or InvalidDataException) {
            throw CrystalSavedReportParameters.Unsupported(ex.Message, ex);
        }
    }

    private static bool MatchesSavedCatalogSlot(string? catalog, int savedRowsId, int offset) => savedRowsId >= offset &&
        string.Equals(catalog, "DataSourceManager " + (savedRowsId - offset).ToString(CultureInfo.InvariantCulture) + "l",
            StringComparison.OrdinalIgnoreCase);

    private static DataTable ReadIndex(OfficeCompoundFileReader.ReadSession compound, CrystalSavedIndexCatalog catalog,
        int decodedBytes, byte[]? formatKey, LegacyImportLimits settings, CancellationToken cancellationToken, string prefix = "",
        bool countedFieldNames = false) {
        // A separate cache must own its allocation, including when a second directory entry could alias it.
        if (catalog.FormulaCache is not null || catalog.Memo is not null) compound.ValidateAllocation();
        using Stream rows = OpenDefinitionStream(compound, catalog.RecordsName, prefix);
        using Stream? formulas = catalog.FormulasName is string cache ? OpenDefinitionStream(compound, cache, prefix) : null;
        using Stream? memos = catalog.MemosName is string memo ? OpenDefinitionStream(compound, memo, prefix) : null;
        return CrystalSavedIndex.Read(rows, catalog, formatKey, settings, decodedBytes, cancellationToken, formulas, memos, countedFieldNames);
    }

    private static TResult ReadFromCompound<TResult>(Stream source, LegacyImportLimits? limits, string resource,
        CancellationToken cancellationToken, Func<OfficeCompoundFileReader.ReadSession, LegacyImportLimits, TResult> read) {
        LegacyImportLimits settings = limits?.Clone() ?? new LegacyImportLimits();
        byte[] bytes = OfficeLegacyImportBuffer.ReadAll(source, settings, cancellationToken);
        return ReadFromCompound(bytes, settings, resource, cancellationToken, read);
    }

    private static TResult ReadFromCompound<TResult>(byte[] bytes, LegacyImportLimits settings, string resource,
        CancellationToken cancellationToken, Func<OfficeCompoundFileReader.ReadSession, LegacyImportLimits, TResult> read) {
        using var container = new MemoryStream(bytes, writable: false);
        try {
            using var compound = new OfficeCompoundFileReader.ReadSession(container, CompoundOptions(settings),
                leaveOpen: true, cancellationToken);
            if (compound.HasInvalidDirectoryTree) throw new InvalidDataException("The Crystal report directory tree is invalid.");
            // A raw slash would make a flat entry indistinguishable from a path through real storages.
            if (compound.Entries.Any(entry => !entry.IsFallback && entry.Name.IndexOf('/') >= 0)) {
                throw new InvalidDataException("A Crystal report directory name contains a storage-path separator.");
            }
            return read(compound, settings);
        } catch (OfficeCompoundStreamLimitExceededException exception) {
            throw CompoundLimit(exception);
        } catch (OfficeDecompressionSizeLimitException exception) {
            throw OfficeInspectionLimit.Exceeded(resource, nameof(settings.MaxResourceBytes), settings.ResourceByteBudget(), exception);
        }
    }

    private static Stream OpenRootStream(OfficeCompoundFileReader.ReadSession compound, string name) =>
        OpenDefinitionStream(compound, name, string.Empty);

    private static Stream OpenDefinitionStream(OfficeCompoundFileReader.ReadSession compound, string name, string prefix) =>
        TryOpenDefinitionStream(compound, name, prefix: prefix)
            ?? throw new InvalidDataException(prefix.Length == 0 ? $"The Crystal report must have one root {name} stream."
                : $"The Crystal report must have one {prefix}{name} stream in its definition scope.");

    private static Stream? TryOpenDefinitionStream(OfficeCompoundFileReader.ReadSession compound, string name, bool indexed = false,
        string prefix = "") => FindDefinitionStreamPath(compound, name, indexed, prefix) is { } path ? compound.OpenStream(path) : null;

    private static string? FindDefinitionStreamPath(OfficeCompoundFileReader.ReadSession compound, string name, bool indexed = false,
        string prefix = "") {
        string fullName = prefix + name;
        var matches = compound.Entries.Where(entry => entry.IsStream && !entry.IsFallback
            && (indexed ? entry.Path.StartsWith(fullName + " ", StringComparison.OrdinalIgnoreCase)
                           && entry.Path.IndexOf('/', prefix.Length) < 0
                : string.Equals(entry.Path, fullName, StringComparison.OrdinalIgnoreCase))).Take(2).ToArray();
        if (matches.Length > 1) {
            if (prefix.Length == 0) throw new InvalidDataException($"The Crystal report must have one root {name} stream.");
            throw new InvalidDataException($"The Crystal report must have one {fullName} stream in its definition scope.");
        }
        return matches.Length == 0 ? null : matches[0].Path;
    }

    private static CrystalDefinitionEnvelope? ReadDefinitionEnvelope(Stream container, CrystalContainerStream contents,
        LegacyImportLimits settings, CancellationToken cancellationToken) {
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

    private static OfficeLimitExceededException CompoundLimit(OfficeCompoundStreamLimitExceededException exception) =>
        OfficeInspectionLimit.Exceeded("crystal-report-container", OfficeInspectionLimit.CompoundOption(exception,
            nameof(LegacyImportLimits.MaxCompoundStreams), nameof(LegacyImportLimits.MaxCompoundStreams)) ?? exception.LimitName,
            exception.MaximumValue, exception);

    private static OfficeCompoundReadOptions CompoundOptions(LegacyImportLimits settings) => new(
        maxDirectoryEntries: settings.MaxCompoundStreams, maxStreamCount: settings.MaxCompoundStreams,
        maxStreamBytes: settings.InputByteBudget(), maxTotalStreamBytes: settings.InputByteBudget(), preserveResourceLimits: true);

    internal static string GetSha256(byte[] bytes) {
        using var sha256 = SHA256.Create();
        return BitConverter.ToString(sha256.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
    }
}
