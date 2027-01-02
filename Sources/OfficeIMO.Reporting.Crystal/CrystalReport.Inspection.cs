using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReport {
    /// <summary>Inventories native declarations and checks the data and print definitions without running the report.</summary>
    /// <remarks>The count describes the saved-record catalog. Inspection leaves saved-row payloads unread.</remarks>
    internal static CrystalReportInspection InspectReport(Stream source, byte[]? formatKey, int defaultPrintMarginTwips,
        LegacyImportLimits? limits = null, CancellationToken cancellationToken = default, bool usePortablePrinterFonts = false,
        (int Width, int Height)? defaultPaperTwips = null, bool expandOnDemandSubreports = false) {
        LegacyImportLimits settings = limits?.Clone() ?? new LegacyImportLimits();
        byte[] sourceBytes = OfficeLegacyImportBuffer.ReadAll(source, settings, cancellationToken);
        return ReadFromCompound(sourceBytes, settings, "crystal-report-definition", cancellationToken, (compound, options) => {
            var (data, inspectedRecords) = ReadRootDefinition(compound, formatKey, options, cancellationToken);
            return InspectDecoded(sourceBytes, compound, data, inspectedRecords, data.Length, formatKey, defaultPrintMarginTwips,
                options, cancellationToken, usePortablePrinterFonts, defaultPaperTwips, expandOnDemandSubreports);
        });
    }

    private static CrystalReportInspection InspectDecoded(byte[] sourceBytes, OfficeCompoundFileReader.ReadSession compound,
        byte[] data, int inspectedRecords, int decoded, byte[]? formatKey, int defaultPrintMarginTwips, LegacyImportLimits options,
        CancellationToken cancellationToken, bool usePortablePrinterFonts, (int Width, int Height)? defaultPaperTwips,
        bool expandOnDemandSubreports, Dictionary<int, byte[]>? children = null, CrystalDefinitionBudget? inspection = null) {
        var features = CrystalReportInspection.ReadFeatures(data, cancellationToken);
        var result = new CrystalReportInspection(GetSha256(sourceBytes), GetSha256(data), features);
        cancellationToken.ThrowIfCancellationRequested();
        try {
            var (catalog, decodedBytes, savedDataDiagnostic) = ReadSavedCatalog(compound, data, ref inspectedRecords, formatKey,
                options, cancellationToken, allowUnsupportedLayout: true, bytesAlreadyDecoded: decoded, inspection: inspection);
            if (catalog?.Memo is not null && features.ContainsKey(CrystalReportFeature.SubreportObject)) {
                savedDataDiagnostic = new ReportException("CRYSTAL_SAVED_CATALOG_UNSUPPORTED", "DataSourceManager",
                    CrystalSavedIndex.SubreportMemoMessage);
            }
            result = result with { DeclaredSavedRows = catalog?.RecordCount, SavedDataDiagnostic = savedDataDiagnostic };
            var report = CompileReport(compound, data, catalog, decodedBytes, inspectedRecords, formatKey, useSavedData: false,
                defaultPrintMarginTwips, options, cancellationToken, usePortablePrinterFonts, defaultPaperTwips: defaultPaperTwips,
                expandOnDemandSubreports: expandOnDemandSubreports, decodedChildren: children, inspection: inspection);
            return result with {
                Definition = report.Definition,
                Fingerprint = children is null ? Fingerprint(compound, result.DefinitionSha256, cancellationToken) : null,
                SavedDataDiagnostic = savedDataDiagnostic ?? (catalog is null ? null : report.RefreshRequired),
                RecordSelectionUsesParameters = report.RecordSelectionUsesParameters,
                CommandUsesParameters = report.CommandUsesParameters
            };
        } catch (ReportException exception) when (exception.Code == "CRYSTAL_DATA_UNSUPPORTED") {
            return result with { DataDiagnostic = exception };
        } catch (NotSupportedException exception) {
            return result with { DataDiagnostic = new ReportException("CRYSTAL_DATA_UNSUPPORTED", "Contents", exception.Message, exception) };
        }
    }
}
