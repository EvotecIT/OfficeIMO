using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddDiagnostic(
        List<OfficeDiagnostic> diagnostics,
        string code,
        string message,
        OfficeConversionLossKind lossKind) {
        diagnostics.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning,
            code,
            message,
            "PowerPoint slide",
            lossKind));
    }
}
