using System.Globalization;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReportImport {
    /// <summary>Gets the inert estate inspector for native Crystal report containers and accessible definitions.</summary>
    /// <remarks>This instance has no format key, so encrypted definitions are reported as blocked.</remarks>
    public static ReportEstateFormat EstateFormat { get; } = CreateEstateFormat(formatKey: null);

    /// <summary>Creates an inert estate inspector that reads encrypted definitions with the supplied format key.</summary>
    /// <param name="options">The read options. The format key is copied when the inspector is created.</param>
    public static ReportEstateFormat CreateEstateFormat(CrystalReportOptions options) {
        if (options is null) throw new ArgumentNullException(nameof(options));
        options.Validate();
        return CreateEstateFormat(options.FormatKey, options.DefaultMarginTwips, options.UsePortablePrinterFonts,
            options.Limits?.Clone(), options.DefaultPaperTwips);
    }

    internal static ReportEstateFormat CreateEstateFormat(byte[]? formatKey, int defaultPrintMarginTwips = 200,
        bool usePortablePrinterFonts = false, OfficeLegacyImportLimits? limits = null,
        (int Width, int Height)? defaultPaperTwips = null) {
        byte[]? key = formatKey is null ? null : (byte[])formatKey.Clone();
        return new ReportEstateFormat("Crystal Reports", [".rpt"], (source, token) => {
            long start = source.Position;
            var container = InspectContainer(source, limits, token);
            if (container.DefinitionEnvelope is not { } envelope || (!container.HasReportDirectory && !HasSavedDirectory(container))) {
                return new ReportEstateInspection(Finding: new ReportEstateFinding("CRYSTAL_ESTATE_UNKNOWN_CONTAINER", ReportEstateStatus.Unknown));
            }

            string profile = string.Format(CultureInfo.InvariantCulture, "Crystal {0:X4}/{1:X4}{2}",
                envelope.Schema, envelope.WireVersion, envelope.IsEncrypted ? " protected" : "");
            if (envelope.IsEncrypted && !CrystalDefinitionPayload.HasFormatKey(key)) return Protected(profile);

            source.Position = start;
            try {
                var inspected = InspectReport(source, key, defaultPrintMarginTwips, limits, token,
                    usePortablePrinterFonts, defaultPaperTwips);
                var features = inspected.Features.ToDictionary(item => item.Key.ToString(), item => item.Value, StringComparer.Ordinal);
                // Root Contents alone does not identify prompts, saved data descriptors or separate print resources.
                return new ReportEstateInspection(profile, inspected.Fingerprint, "crystal-inputs-v1", Definition: inspected.Definition, Features: features,
                    DeclaredSavedRows: inspected.DeclaredSavedRows, Finding: inspected.DataDiagnostic is { } problem
                        ? new ReportEstateFinding(problem.Code, ReportEstateStatus.Blocked) : null,
                    SavedDataFinding: inspected.SavedDataDiagnostic is { } savedProblem
                        ? new ReportEstateFinding(savedProblem.Code, ReportEstateStatus.Blocked) : null);
            } catch (ReportException exception) when (exception.Code == CrystalDefinitionPayload.FormatKeyRequiredCode) {
                // A child or data-source stream can be encrypted even when the root definition is not.
                return Protected(profile);
            } catch (NotSupportedException) {
                return new ReportEstateInspection(profile,
                    Finding: new ReportEstateFinding("CRYSTAL_ESTATE_UNKNOWN_DEFINITION", ReportEstateStatus.Unknown));
            }
        });
    }

    private static bool HasSavedDirectory(CrystalReportContainer container) =>
        container.Streams.Any(stream => IsRootIndex(stream.Path, "DataSourceManager ")) &&
        container.Streams.Any(stream => IsRootIndex(stream.Path, "SavedRecordsStream "));

    private static bool IsRootIndex(string path, string prefix) =>
        path.IndexOf('/') < 0 && path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);

    private static ReportEstateInspection Protected(string profile) => new(profile,
        Finding: new ReportEstateFinding("CRYSTAL_ESTATE_PROTECTED_DEFINITION", ReportEstateStatus.Blocked));
}
