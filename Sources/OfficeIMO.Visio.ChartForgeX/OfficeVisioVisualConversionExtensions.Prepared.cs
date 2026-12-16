using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;

using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Visio.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    private static void ApplyResolvedLabelGeometry(VisioPage page,
        VisualArtifactInterchangeEnvelope envelope, OfficeVisioVisualOptions options) {
        var edges = envelope.Edges.Where(edge => edge.ResolvedLabelBounds.HasValue)
            .ToDictionary(edge => edge.Id, edge => edge.ResolvedLabelBounds!.Value);
        foreach (var connector in page.Connectors) {
            if (string.IsNullOrWhiteSpace(connector.Label) || !edges.TryGetValue(connector.Id, out var bounds)) continue;
            double ppi = options.Dpi;
            connector.LabelPlacement = VisioConnectorLabelPlacement.At(
                OfficeLength.Inches((bounds.X + bounds.Width / 2) / ppi),
                OfficeLength.Inches((envelope.Height!.Value - bounds.Y - bounds.Height / 2) / ppi),
                OfficeLength.Inches(bounds.Width / ppi), OfficeLength.Inches(bounds.Height / ppi));
        }
    }

    private static void ReportPreservedRouteBounds(IReadOnlyList<VisioConnectorWaypoint> points,
        VisualArtifactInterchangeEnvelope envelope, double ppi,
        OfficeVisioVisualConversionReport report, string edgeId) {
        if (points.Any(point => point.XInches < 0 || point.YInches < 0 || point.XInches > envelope.Width!.Value / ppi || point.YInches > envelope.Height!.Value / ppi)) {
            report.Warn(OfficeVisioVisualDiagnosticCode.GeometryOutsidePage, OfficeVisioVisualEntityKind.Edge, edgeId, "route",
                "The preserved connector extends beyond the declared page.");
        }
    }
}
