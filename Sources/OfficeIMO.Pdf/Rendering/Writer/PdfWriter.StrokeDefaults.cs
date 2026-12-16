using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Preserve the PDF painter's established presets. Other formats use their
    // own dash lengths and cap defaults through the shared drawing model.
    private static double[]? PdfPresetDashPattern(OfficeStrokeDashStyle style, double width) {
        double unit = Math.Max(.1D, width);
        return style switch {
            OfficeStrokeDashStyle.Dash => new[] { 3 * unit, 1.5 * unit },
            OfficeStrokeDashStyle.Dot => new[] { unit, 1.5 * unit },
            OfficeStrokeDashStyle.DashDot => new[] { 3 * unit, 1.5 * unit, unit, 1.5 * unit },
            OfficeStrokeDashStyle.DashDotDot => new[] { 3 * unit, 1.5 * unit, unit, 1.5 * unit, unit, 1.5 * unit },
            OfficeStrokeDashStyle.LongDash => new[] { 6 * unit, 2 * unit },
            OfficeStrokeDashStyle.LongDashDot => new[] { 6 * unit, 2 * unit, unit, 2 * unit },
            OfficeStrokeDashStyle.LongDashDotDot => new[] { 6 * unit, 2 * unit, unit, 2 * unit, unit, 2 * unit },
            OfficeStrokeDashStyle.SystemDash => new[] { 3 * unit, unit },
            OfficeStrokeDashStyle.SystemDot => new[] { unit, unit },
            OfficeStrokeDashStyle.SystemDashDot => new[] { 3 * unit, unit, unit, unit },
            OfficeStrokeDashStyle.SystemDashDotDot => new[] { 3 * unit, unit, unit, unit, unit, unit },
            _ => null
        };
    }

    private static OfficeStrokeLineCap PdfPresetLineCap(OfficeStrokeDashStyle style) =>
        style is OfficeStrokeDashStyle.Dot or OfficeStrokeDashStyle.DashDot or OfficeStrokeDashStyle.DashDotDot
            or OfficeStrokeDashStyle.LongDashDot or OfficeStrokeDashStyle.LongDashDotDot
            or OfficeStrokeDashStyle.SystemDot or OfficeStrokeDashStyle.SystemDashDot or OfficeStrokeDashStyle.SystemDashDotDot
            ? OfficeStrokeLineCap.Round : OfficeStrokeLineCap.Butt;

    private static double PdfPaintMiterLimit(OfficeShape shape) =>
        // The compact painter retains PDF's implicit limit of ten; the exact
        // painter emits the model's limit, including an explicit miter join.
        shape.Transform.HasValue || RequiresExactStrokeWriter(shape) ? shape.StrokeMiterLimit : 10D;
}
