using System.Globalization;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt.Internal {
    /// <summary>Gives DrawingML shapes the proportions that OfficeArt shapes show.</summary>
    internal static class LegacyPptShapeGeometryMapper {
        private const double PointsPerMasterUnit = 72D / 576D;

        /// <summary>Writes the outline of a freeform or the adjustments of a preset into shape properties that have an <c>a:prstGeom</c>.</summary>
        internal static void Apply(LegacyPptShape source, OfficeXmlNode shapeProperties) {
            if (source.Freeform is { } freeform) {
                OfficeDrawingGeometryWriter.SetCustomGeometry(shapeProperties, freeform.Width, freeform.Height, freeform.Paths, freeform.TextArea);
                return;
            }
            OfficeXmlNode preset = shapeProperties.Child(LegacyPptXml.A, "prstGeom");
            if (preset.IsNone) return;
            double width = Math.Max(1D, source.Bounds.Width) * PointsPerMasterUnit, height = Math.Max(1D, source.Bounds.Height) * PointsPerMasterUnit;
            IReadOnlyList<int?> own = source.Geometry.AdjustmentValues;
            // The adjustments of an arc are angles, which nothing here reads.
            if (OfficeArtPresetShapes.IsDrawnDifferently(source.OfficeArtShapeType)
                && (source.OfficeArtShapeType == OfficeArtPresetShapes.Trapezoid || !source.Geometry.HasAdjustments)) {
                OfficeDrawingGeometryWriter.SetCustomGeometry(shapeProperties, width, height, OfficeArtPresetShapes.GetOutline(source.OfficeArtShapeType, own[0], width, height));
                return;
            }
            IReadOnlyDictionary<string, long> adjustments = OfficeArtPresetShapes.ReadAdjustments(source.OfficeArtShapeType, preset.Attribute("prst") ?? "rect", own, width, height);
            if (adjustments.Count == 0) return;
            OfficeXmlNode values = preset.Child(LegacyPptXml.A, "avLst");
            if (values.IsNone) values = preset.AppendNew(LegacyPptXml.A, "avLst");
            values.RemoveChildren(LegacyPptXml.A, "gd");
            foreach (KeyValuePair<string, long> adjustment in adjustments) {
                OfficeXmlNode guide = values.AppendNew(LegacyPptXml.A, "gd");
                guide.SetAttribute("name", adjustment.Key);
                guide.SetAttribute("fmla", "val " + adjustment.Value.ToString(CultureInfo.InvariantCulture));
            }
        }
    }
}
