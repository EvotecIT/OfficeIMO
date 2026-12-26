using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        /// <summary>The narrowest line whose width sizes its arrow heads: thinner lines have the heads of this one.</summary>
        private const double MinimumNativeLineEndBasis = 2D;

        private static void ApplyNativeDrawingLineEnds(OfficeShape shape, OfficeXmlNode outline) {
            if (outline.IsNone || shape.Kind is not (OfficeShapeKind.Line or OfficeShapeKind.Path)) return;
            shape.StrokeStartMarker = CreateNativeDrawingLineEnd(outline.Child(A, "headEnd"), shape.StrokeWidth);
            shape.StrokeEndMarker = CreateNativeDrawingLineEnd(outline.Child(A, "tailEnd"), shape.StrokeWidth);
        }

        private static OfficeLineMarker? CreateNativeDrawingLineEnd(OfficeXmlNode end, double lineWidth) =>
            CreateNativeLineEnd(end.Attr("type") switch {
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
            CreateNativeLineEnd(GetNativeOpenXmlAttribute(stroke, end)?.ToLowerInvariant() switch {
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

        /// <summary>
        /// An arrow head in Word's proportions. A solid head is 2, 3 or 5 line widths wide and long. Its tip lies on the end
        /// of the line, which stops inside the head; a diamond or an oval is centered on the end. The open head is stroked
        /// with the line's own width, and the outer point of its miter lies on the end of the line.
        /// </summary>
        private static OfficeLineMarker? CreateNativeLineEnd(OfficeLineMarkerKind kind, int widthSize, int lengthSize, double lineWidth) {
            if (kind == OfficeLineMarkerKind.None || lineWidth <= 0D) return null;
            double basis = Math.Max(lineWidth, MinimumNativeLineEndBasis);
            if (kind == OfficeLineMarkerKind.Arrow) {
                double openWidth = basis * (widthSize == 0 ? 2.5D : widthSize == 1 ? 3.5D : 5D);
                double openLength = basis * (lengthSize == 0 ? 2D : lengthSize == 1 ? 3D : 4.5D);
                double miter = lineWidth / 2D * Math.Sqrt(openLength * openLength + openWidth * openWidth / 4D) / (openWidth / 2D);
                return new OfficeLineMarker(kind, openWidth, openLength) { TipOffset = -miter, LineInset = miter, RoundCaps = true };
            }
            double width = basis * GetFactor(widthSize), length = basis * GetFactor(lengthSize);
            return kind switch {
                OfficeLineMarkerKind.Triangle => new OfficeLineMarker(kind, width, length) { LineInset = length - basis / 2D },
                OfficeLineMarkerKind.Stealth => new OfficeLineMarker(kind, width, length) {
                    NotchLength = basis * (lengthSize + 1), LineInset = basis * (lengthSize + 1)
                },
                _ => new OfficeLineMarker(kind, width, length) { TipOffset = length / 2D }
            };

            static double GetFactor(int size) => size == 0 ? 2D : size == 1 ? 3D : 5D;
        }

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
