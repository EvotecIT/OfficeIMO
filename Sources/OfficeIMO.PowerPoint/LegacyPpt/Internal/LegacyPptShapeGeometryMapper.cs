using System.Globalization;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt.Internal {
    /// <summary>Applies the adjustments of OfficeArt shape types to DrawingML preset geometries.</summary>
    internal static class LegacyPptShapeGeometryMapper {
        /// <summary>Writes the adjustment of a rounded rectangle or donut onto its <c>a:prstGeom</c>.</summary>
        internal static void ApplyExactPresetAdjustments(ushort shapeType,
            OfficeArtShapeGeometry source, OfficeXmlNode presetGeometry) {
            ArgumentNullException.ThrowIfNull(source);
            if (presetGeometry.IsNone) throw new ArgumentNullException(nameof(presetGeometry));
            if (shapeType is not 2 and not 23 || !source.AdjustmentValues[0].HasValue) return;

            long scaled = OfficeArtPresetShapes.FromOfficeArtAdjustment(source.AdjustmentValues[0]!.Value);
            OfficeXmlNode values = presetGeometry.Child(LegacyPptXml.A, "avLst");
            if (values.IsNone) values = presetGeometry.AppendNew(LegacyPptXml.A, "avLst");
            values.RemoveChildren(LegacyPptXml.A, "gd");
            OfficeXmlNode guide = values.AppendNew(LegacyPptXml.A, "gd");
            guide.SetAttribute("name", "adj");
            guide.SetAttribute("fmla", "val " + scaled.ToString(CultureInfo.InvariantCulture));
        }
    }
}
