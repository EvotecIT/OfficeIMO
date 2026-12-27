using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddAutoShape(OfficeDrawing drawing, PowerPointShape shape, List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping, OfficeXmlNode colorScheme) {
        string? presetName = GetAutoShapePresetName(shape);
        if (IsZeroThicknessLinePreset(presetName) && TryAddZeroThicknessLine(drawing, shape, diagnostics, mapping, presetName, colorScheme)) {
            return;
        }

        // A bent or curved connector between aligned sites has no extent on one axis and is drawn as a straight line.
        if ((IsBentConnectorPreset(presetName) || IsCurvedConnectorPreset(presetName))
            && TryAddZeroThicknessLine(drawing, shape, diagnostics, mapping, "line", colorScheme)) {
            return;
        }

        if (IsBentConnectorPreset(presetName) && TryAddBentConnector(drawing, shape, diagnostics, mapping, colorScheme)) {
            return;
        }

        if (IsCurvedConnectorPreset(presetName) && TryAddCurvedConnector(drawing, shape, diagnostics, mapping, colorScheme)) {
            return;
        }

        if (!TryGetBounds(shape, drawing, diagnostics, mapping, out double left, out double top, out double width, out double height)) {
            return;
        }

        if (TryAddCustomGeometryShape(drawing, shape, left, top, width, height, diagnostics, mapping, colorScheme)) {
            return;
        }

        if (!TryCreatePresetForExport(shape, presetName, width, height, out OfficeShape? drawingShape,
                mapping.MapHorizontalLength(1D), mapping.MapVerticalLength(1D))
            || drawingShape == null) {
            AddUnsupportedShapeDiagnostic(diagnostics, shape, "Skipped a PowerPoint auto shape geometry that is not yet projected through OfficeIMO.Drawing.");
            return;
        }

        ApplyShapeStyle(drawingShape, shape, colorScheme, mapping, diagnostics);
        ApplyShapeTransform(drawingShape, shape, width, height);
        drawing.AddShape(drawingShape, left, top);
    }

    /// <summary>Creates a preset outline with the adjustments stored in the shape, such as the radius of rounded corners.</summary>
    internal static bool TryCreatePresetForExport(PowerPointShape source, string? presetName, double width, double height, out OfficeShape? shape,
        double scaleX = 1D, double scaleY = 1D) {
        IReadOnlyDictionary<string, long> adjustments = PowerPointAutoShape.ReadAdjustmentValues(GetShapePropertiesElement(source).Child(D, "prstGeom").Child(D, "avLst"));
        if (presetName == "roundRect" && width > 0D && height > 0D && adjustments.TryGetValue("adj", out long corner)) {
            shape = OfficeShape.RoundedRectangle(width, height, Math.Min(width, height) * Math.Min(50000L, Math.Max(0L, corner)) / 100000D);
            return true;
        }
        return OfficeShapePresets.TryCreate(presetName, width, height, adjustments, out shape, scaleX, scaleY);
    }

    private static string? GetAutoShapePresetName(PowerPointShape shape) {
        return GetShapePropertiesElement(shape).Child(D, "prstGeom").Attribute("prst");
    }
}
