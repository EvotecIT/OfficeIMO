using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// Word blurs a shadow with a deviation of a third of its blur radius; the shared effect takes half of the radius it is given.
        /// </summary>
        private const double NativeShadowBlurShare = 2D / 3D;

        /// <summary>
        /// Gives a DrawingML shape its outer shadow: the one of its own effect list, or the one of the theme effect that
        /// its style refers to. An own effect list replaces the theme's, also when it is empty.
        /// </summary>
        private static void ApplyNativeDrawingShadow(OfficeShape shape, OfficeXmlNode properties, IReadOnlyDictionary<string, OfficeColor> themeColors) {
            if (properties.IsNone || properties.Child(A, "effectDag").Exists) return;
            OfficeXmlNode effects = properties.Child(A, "effectLst");
            if (effects.IsNone) {
                OfficeXmlNode reference = properties.Parent.Child(Wps, "style").Child(A, "effectRef");
                effects = GetNativeThemeEffects(properties, ParseUInt32(reference.Attr("idx")));
                if (effects.IsNone) return;
                if (TryGetNativeDrawingColor(reference, out OfficeColor styleColor, themeColors)) {
                    var colors = themeColors.ToDictionary(entry => entry.Key, entry => entry.Value, StringComparer.Ordinal);
                    colors["phClr"] = styleColor;
                    themeColors = colors;
                }
            }

            OfficeXmlNode shadow = effects.Child(A, "outerShdw");
            if (shadow.IsNone || !TryGetNativeDrawingColor(shadow, out OfficeColor color, themeColors) || color.A == 0) return;
            double distance = ConvertNativeEmusToPoints(Math.Max(0L, shadow.Int64Attr("dist") ?? 0L));
            double blur = ConvertNativeEmusToPoints(Math.Max(0L, shadow.Int64Attr("blurRad") ?? 0L));
            if (distance <= 0D && blur <= 0D) return;
            double angle = (shadow.Int64Attr("dir") ?? 0L) / 60000D;
            OfficeXmlNode transform = properties.Child(A, "xfrm");
            // The shadow is turned together with its shape. It is flipped with it as well, unless the document says that
            // the shadow keeps its own direction.
            bool followsShape = ParseBoolean(shadow.Attr("rotWithShape")) != false;
            if (!followsShape) angle -= (transform.Int64Attr("rot") ?? 0L) / 60000D;
            double radians = angle * Math.PI / 180D;
            double across = followsShape && ParseBoolean(transform.Attr("flipH")) == true ? -distance : distance;
            double down = followsShape && ParseBoolean(transform.Attr("flipV")) == true ? -distance : distance;
            shape.Shadow = new OfficeShadow(OfficeColor.FromRgb(color.R, color.G, color.B), color.A / 255D,
                across * Math.Cos(radians), down * Math.Sin(radians), blur * NativeShadowBlurShare);
        }

        /// <summary>
        /// Whether a shape's shadow, its own or the one of its theme, is scaled or skewed. The PDF draws a shadow in the size
        /// and the form of its shape.
        /// </summary>
        private static bool HasNativeReshapedShadow(OfficeXmlNode properties) {
            OfficeXmlNode effects = properties.Child(A, "effectLst");
            if (effects.IsNone) effects = GetNativeThemeEffects(properties, ParseUInt32(properties.Parent.Child(Wps, "style").Child(A, "effectRef").Attr("idx")));
            return IsNativeReshapedShadow(effects.Child(A, "outerShdw"));
        }

        private static bool IsNativeReshapedShadow(OfficeXmlNode shadow) =>
            shadow.Attr("sx") is not (null or "100000" or "100%") || shadow.Attr("sy") is not (null or "100000" or "100%") ||
            shadow.Attr("kx") is not (null or "0") || shadow.Attr("ky") is not (null or "0");

        /// <summary>The effects of the theme's effect style with this one-based index, or <see cref="OfficeXmlNode.None"/>.</summary>
        private static OfficeXmlNode GetNativeThemeEffects(OfficeXmlNode properties, uint? index) {
            if (index is not > 0U) return default;
            OfficeXmlNode theme = properties.PackageThemeNode();
            if (theme.IsNone) return default;
            return theme.Child(A, "themeElements").Child(A, "fmtScheme").Child(A, "effectStyleLst").Elements()
                .Where(child => child.Is(A, "effectStyle")).Skip((int)Math.Min(index.Value, int.MaxValue) - 1).FirstOrDefault().Child(A, "effectLst");
        }
    }
}
