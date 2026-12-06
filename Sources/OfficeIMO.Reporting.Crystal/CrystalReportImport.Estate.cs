using System.Globalization;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReportImport {
    /// <summary>Gets the inert estate inspector for native Crystal report containers and accessible definitions.</summary>
    public static ReportEstateFormat EstateFormat { get; } = CreateEstateFormat(null);

    internal static ReportEstateFormat CreateEstateFormat(byte[]? formatKey, int defaultPrintMarginTwips = 200,
        bool usePortablePrinterFonts = false) {
        byte[]? key = formatKey is null ? null : (byte[])formatKey.Clone();
        return new ReportEstateFormat("Crystal Reports", [".rpt"], (source, token) => {
            long start = source.Position;
            var container = InspectContainer(source, cancellationToken: token);
            if (!container.HasReportDirectory || container.DefinitionEnvelope is not { } envelope) {
                return new ReportEstateInspection(Finding: new ReportEstateFinding("CRYSTAL_ESTATE_UNKNOWN_CONTAINER", ReportEstateStatus.Unknown));
            }

            string profile = string.Format(CultureInfo.InvariantCulture, "Crystal {0:X4}/{1:X4}{2}",
                envelope.Schema, envelope.WireVersion, envelope.IsEncrypted ? " protected" : "");
            if (envelope.IsEncrypted && key is null) {
                return new ReportEstateInspection(profile,
                    Finding: new ReportEstateFinding("CRYSTAL_ESTATE_PROTECTED_DEFINITION", ReportEstateStatus.Blocked));
            }

            source.Position = start;
            try {
                var inspected = InspectReport(source, key, defaultPrintMarginTwips, cancellationToken: token,
                    usePortablePrinterFonts: usePortablePrinterFonts);
                var features = inspected.Features.ToDictionary(item => item.Key.ToString(), item => item.Value, StringComparer.Ordinal);
                // Root Contents alone does not identify prompts, saved data descriptors or separate print resources.
                return new ReportEstateInspection(profile, Definition: inspected.Definition, Features: features,
                    DeclaredSavedRows: inspected.DeclaredSavedRows, Finding: inspected.DataDiagnostic is { } problem
                        ? new ReportEstateFinding(problem.Code, ReportEstateStatus.Blocked) : null,
                    SavedDataFinding: inspected.SavedDataDiagnostic is { } savedProblem
                        ? new ReportEstateFinding(savedProblem.Code, ReportEstateStatus.Blocked) : null);
            } catch (NotSupportedException) {
                return new ReportEstateInspection(profile,
                    Finding: new ReportEstateFinding("CRYSTAL_ESTATE_UNKNOWN_DEFINITION", ReportEstateStatus.Unknown));
            }
        });
    }
}
