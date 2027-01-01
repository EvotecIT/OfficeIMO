using System.Globalization;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReport {
    /// <summary>Gets the Crystal Reports format for <see cref="ReportInventory"/>.</summary>
    /// <remarks>It has no format key, so encrypted reports are listed as blocked. Use <see cref="CreateFormat(CrystalReportLoadOptions)"/> to supply one.</remarks>
    public static ReportFormat Format { get; } = CreateFormat(formatKey: null);

    /// <summary>Creates the Crystal Reports format for <see cref="ReportInventory"/> with load settings, such as a format key.</summary>
    /// <param name="options">The load settings. They are copied now.</param>
    public static ReportFormat CreateFormat(CrystalReportLoadOptions options) {
        if (options is null) throw new ArgumentNullException(nameof(options));
        options.Validate();
        return CreateFormat(options.FormatKey, options.MarginTwips, options.SubstitutePrinterFonts,
            options.EffectiveLimits(), options.PaperTwips, options.ExpandOnDemandSubreports);
    }

    internal static ReportFormat CreateFormat(byte[]? formatKey, int defaultPrintMarginTwips = 200,
        bool usePortablePrinterFonts = false, LegacyImportLimits? limits = null,
        (int Width, int Height)? defaultPaperTwips = null, bool expandOnDemandSubreports = false) {
        byte[]? key = formatKey is null ? null : (byte[])formatKey.Clone();
        return new ReportFormat("Crystal Reports", [".rpt"], (source, token) => {
            long start = source.Position;
            var container = InspectContainer(source, limits, token);
            if (container.DefinitionEnvelope is not { } envelope || (!container.HasReportDirectory && !HasSavedDirectory(container))) {
                return new ReportInventoryInspection(Finding: new ReportInventoryFinding("CRYSTAL_INVENTORY_UNKNOWN_CONTAINER", ReportInventoryStatus.Unknown));
            }

            string profile = string.Format(CultureInfo.InvariantCulture, "Crystal {0:X4}/{1:X4}{2}",
                envelope.Schema, envelope.WireVersion, envelope.IsEncrypted ? " protected" : "");
            if (envelope.IsEncrypted && !CrystalDefinitionPayload.HasFormatKey(key)) return Protected(profile);

            source.Position = start;
            try {
                var inspected = InspectReport(source, key, defaultPrintMarginTwips, limits, token,
                    usePortablePrinterFonts, defaultPaperTwips, expandOnDemandSubreports);
                var features = inspected.Features.ToDictionary(item => item.Key.ToString(), item => item.Value, StringComparer.Ordinal);
                // Root Contents alone does not identify prompts, saved data descriptors or separate print resources.
                return new ReportInventoryInspection(profile, inspected.Fingerprint, "crystal-inputs-v2", IsEncrypted: envelope.IsEncrypted, Definition: inspected.Definition, Features: features,
                    DeclaredSavedRows: inspected.DeclaredSavedRows, Finding: inspected.DataDiagnostic is { } problem
                        ? new ReportInventoryFinding(problem.Code, ReportInventoryStatus.Blocked) : null,
                    SavedDataFinding: inspected.SavedDataDiagnostic is { } savedProblem
                        ? new ReportInventoryFinding(savedProblem.Code, ReportInventoryStatus.Blocked) : null);
            } catch (ReportException exception) when (exception.Code == CrystalDefinitionPayload.FormatKeyRequiredCode) {
                // A child or data-source stream can be encrypted even when the root definition is not.
                return Protected(profile);
            } catch (NotSupportedException) {
                return new ReportInventoryInspection(profile, IsEncrypted: envelope.IsEncrypted,
                    Finding: new ReportInventoryFinding("CRYSTAL_INVENTORY_UNKNOWN_DEFINITION", ReportInventoryStatus.Unknown));
            }
        });
    }

    private static bool HasSavedDirectory(CrystalReportContainer container) =>
        container.Streams.Any(stream => IsRootIndex(stream.Path, "DataSourceManager ")) &&
        container.Streams.Any(stream => IsRootIndex(stream.Path, "SavedRecordsStream "));

    private static bool IsRootIndex(string path, string prefix) =>
        path.IndexOf('/') < 0 && path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);

    private static ReportInventoryInspection Protected(string profile) => new(profile, IsEncrypted: true,
        Finding: new ReportInventoryFinding("CRYSTAL_INVENTORY_PROTECTED_DEFINITION", ReportInventoryStatus.Blocked));
}
