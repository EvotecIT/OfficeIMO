using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private static void ApplyNativeDrawingLineEnds(OfficeShape shape, OfficeXmlNode outline) {
            if (outline.IsNone || shape.Kind is not (OfficeShapeKind.Line or OfficeShapeKind.Path)) return;
            shape.StrokeStartMarker = CreateNativeDrawingLineEnd(outline.Child(A, "headEnd"), shape.StrokeWidth);
            shape.StrokeEndMarker = CreateNativeDrawingLineEnd(outline.Child(A, "tailEnd"), shape.StrokeWidth);
        }

        private static OfficeLineMarker? CreateNativeDrawingLineEnd(OfficeXmlNode end, double lineWidth) =>
            OfficeLineMarker.CreateOfficeLineEnd(end.Attr("type") switch {
                "triangle" => OfficeLineMarkerKind.Triangle,
                "stealth" => OfficeLineMarkerKind.Stealth,
                "diamond" => OfficeLineMarkerKind.Diamond,
                "oval" => OfficeLineMarkerKind.Oval,
                "arrow" => OfficeLineMarkerKind.Arrow,
                _ => OfficeLineMarkerKind.None
            }, GetNativeLineEndSize(end.Attr("w")), GetNativeLineEndSize(end.Attr("len")), lineWidth);

        private static void ApplyNativeVmlLineEnds(OfficeShape shape, OfficeXmlNode stroke) {
            if (stroke.IsNone || shape.Kind is not (OfficeShapeKind.Line or OfficeShapeKind.Path)) return;
            shape.StrokeStartMarker = CreateNativeVmlLineEnd(stroke, "startarrow", shape.StrokeWidth);
            shape.StrokeEndMarker = CreateNativeVmlLineEnd(stroke, "endarrow", shape.StrokeWidth);
        }

        private static OfficeLineMarker? CreateNativeVmlLineEnd(OfficeXmlNode stroke, string end, double lineWidth) =>
            OfficeLineMarker.CreateOfficeLineEnd(GetNativeOpenXmlAttribute(stroke, end)?.ToLowerInvariant() switch {
                "block" => OfficeLineMarkerKind.Triangle,
                "classic" => OfficeLineMarkerKind.Stealth,
                "diamond" => OfficeLineMarkerKind.Diamond,
                "oval" => OfficeLineMarkerKind.Oval,
                "open" => OfficeLineMarkerKind.Arrow,
                _ => OfficeLineMarkerKind.None
            }, GetNativeLineEndSize(GetNativeOpenXmlAttribute(stroke, end + "width")),
                GetNativeLineEndSize(GetNativeOpenXmlAttribute(stroke, end + "length")), lineWidth);

        private static int GetNativeLineEndSize(string? value) => value?.ToLowerInvariant() switch {
            "sm" or "narrow" or "short" => 0,
            "lg" or "wide" or "long" => 2,
            _ => 1
        };

        /// <summary>The adjustments of a preset shape that are plain values; the others keep their defaults. Null without a preset.</summary>
        private static Dictionary<string, long>? GetNativePresetAdjustments(OfficeXmlNode properties) {
            if (properties.Child(A, "prstGeom").IsNone) return null;
            var adjustments = new Dictionary<string, long>(StringComparer.Ordinal);
            foreach (OfficeXmlNode guide in properties.Child(A, "prstGeom").Child(A, "avLst").Elements()) {
                if (guide.Attr("name") is { Length: > 0 } name && TryReadNativeCornerAdjustment(guide, out double value) && Math.Abs(value) < int.MaxValue)
                    adjustments[name] = (long)value;
            }
            return adjustments;
        }
    }
}
