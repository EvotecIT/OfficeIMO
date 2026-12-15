using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private const double TextEffectEmusPerPoint = 12700D;
        // Word 2010 effects with no CSS counterpart.
        private static readonly string[] UndrawnTextEffects = { "glow", "reflection", "props3d", "scene3d" };

        /// <summary>
        /// A run's text effects as CSS: an outline as a text stroke, a text fill as the text color (it paints over the run
        /// color in Word), and shadow, emboss and imprint as text shadows. Effects Word draws in 3D, glow and reflection
        /// are reported, not drawn.
        /// </summary>
        private static List<string> GetTextEffectStyles(WordParagraph run, WordHtmlExportOptions options) {
            var styles = new List<string>();
            // Most documents set no effects in their styles; their runs only need their own properties read.
            List<OfficeXmlNode> sources = StylesHaveTextEffects(run._document)
                ? WordRunFormatting.EnumerateEffectiveRunPropertySources(run).ToList()
                : new List<OfficeXmlNode> { WordRunFormatting.GetDirectRunProperties(run) };
            OfficeXmlNode Property(Func<OfficeXmlNode, OfficeXmlNode> select) {
                foreach (OfficeXmlNode properties in sources) {
                    OfficeXmlNode property = select(properties);
                    if (property.Exists) return property;
                }
                return default;
            }
            bool IsOn(string name) => Property(_ => _.WChild(name)) is { Exists: true } toggle && toggle.IsOn();

            OfficeXmlNode textFill = Property(_ => _.Child(WordXml.W14, "textFill"));
            if (textFill.Exists) {
                if (textFill.Child(WordXml.W14, "noFill").Exists) styles.Add("-webkit-text-fill-color:transparent");
                else if (GetTextEffectColor(TextEffectFill(textFill), run._document) is string fill) styles.Add("color:" + fill);
            }

            OfficeXmlNode textOutline = Property(_ => _.Child(WordXml.W14, "textOutline"));
            if (textOutline.Exists && !textOutline.Child(WordXml.W14, "noFill").Exists &&
                GetTextEffectColor(TextEffectFill(textOutline), run._document) is string stroke) {
                double width = GetW14Int64(textOutline, "w") is long emus && emus > 0 ? emus / TextEffectEmusPerPoint : 0.75D;
                styles.Add("-webkit-text-stroke:" + FormatTextEffectNumber(width) + "pt " + stroke);
            } else if (IsOn("outline")) {
                // Word's outline font: hollow letters drawn in the text color.
                styles.Add("-webkit-text-stroke:0.04em currentColor");
                styles.Add("-webkit-text-fill-color:transparent");
            }

            var shadows = new List<string>();
            OfficeXmlNode shadow = Property(_ => _.Child(WordXml.W14, "shadow"));
            if (shadow.Exists) {
                shadows.Add(GetW14Shadow(shadow));
            } else if (IsOn("shadow")) {
                shadows.Add("0.05em 0.05em 0 rgba(0,0,0,0.4)");
            }
            // Emboss is lit from the top left so the letters stand out; imprint is lit the other way and sinks them.
            if (IsOn("emboss")) shadows.Add("-0.04em -0.04em 0 rgba(255,255,255,0.8),0.04em 0.04em 0 rgba(0,0,0,0.35)");
            else if (IsOn("imprint")) shadows.Add("-0.04em -0.04em 0 rgba(0,0,0,0.35),0.04em 0.04em 0 rgba(255,255,255,0.8)");
            if (shadows.Count > 0) styles.Add("text-shadow:" + string.Join(",", shadows));

            if (UndrawnTextEffects.Any(name => Property(_ => _.Child(WordXml.W14, name)).Exists)) {
                AddExportDiagnostic(options, "word-text-effect-omitted",
                    "A Word text glow, reflection or 3D effect is not drawn in HTML.", OfficeConversionLossKind.Omission);
            }
            return styles;
        }

        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<WordDocument, object> StyleTextEffects =
            new System.Runtime.CompilerServices.ConditionalWeakTable<WordDocument, object>();

        /// <summary>Whether any style or the document defaults set a text effect, checked once per document.</summary>
        private static bool StylesHaveTextEffects(WordDocument document) =>
            (bool)StyleTextEffects.GetValue(document, _ => {
                foreach (OfficeXmlNode element in WordRunFormatting.GetStylesRoot(_).DescendantElements()) {
                    if (element.NamespaceId == WordXml.W ? element.LocalName is "outline" or "shadow" or "emboss" or "imprint"
                        : element.NamespaceUri == WordXml.W14 && (element.LocalName is "textFill" or "textOutline" or "shadow" ||
                            UndrawnTextEffects.Contains(element.LocalName))) return true;
                }
                return false;
            });

        /// <summary>The paint of a fill or outline: its solid color, or a gradient's first stop.</summary>
        private static OfficeXmlNode TextEffectFill(OfficeXmlNode paint) {
            OfficeXmlNode fill = paint.Child(WordXml.W14, "solidFill");
            return fill.Exists ? fill : paint.Child(WordXml.W14, "gradFill").Child(WordXml.W14, "gsLst").Child(WordXml.W14, "gs");
        }

        private static string? GetTextEffectColor(OfficeXmlNode fill, WordDocument document) {
            if (fill.IsNone) return null;
            if (GetW14Attribute(fill.Child(WordXml.W14, "srgbClr"), "val") is { Length: 6 } rgb) return "#" + rgb.ToLowerInvariant();
            if (GetW14Attribute(fill.Child(WordXml.W14, "schemeClr"), "val") is { Length: > 0 } scheme &&
                WordRunFormatting.ResolveThemeColorHex(scheme, null, null, document) is { Length: 6 } themed) {
                return "#" + themed.ToLowerInvariant();
            }
            return null;
        }

        /// <summary>A Word 2010 outer shadow as a CSS text shadow: its offset from distance and direction, blur and color.</summary>
        private static string GetW14Shadow(OfficeXmlNode shadow) {
            double distance = (GetW14Int64(shadow, "dist") ?? 0L) / TextEffectEmusPerPoint;
            double blur = (GetW14Int64(shadow, "blurRad") ?? 0L) / TextEffectEmusPerPoint;
            double direction = (GetW14Int64(shadow, "dir") ?? 0L) / 60000D * Math.PI / 180D;
            OfficeXmlNode color = shadow.Child(WordXml.W14, "srgbClr");
            string rgb = GetW14Attribute(color, "val") is { Length: 6 } value ? value : "000000";
            double alpha = (GetW14Int64(color.Child(WordXml.W14, "alpha"), "val") ?? 0L) is long transparency && transparency > 0
                ? 1D - transparency / 100000D : 1D;
            int red = int.Parse(rgb.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            int green = int.Parse(rgb.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            int blue = int.Parse(rgb.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            return FormatTextEffectNumber(distance * Math.Cos(direction)) + "pt " + FormatTextEffectNumber(distance * Math.Sin(direction)) + "pt " +
                FormatTextEffectNumber(blur) + "pt rgba(" + red.ToString(CultureInfo.InvariantCulture) + "," + green.ToString(CultureInfo.InvariantCulture) + "," +
                blue.ToString(CultureInfo.InvariantCulture) + "," + FormatTextEffectNumber(Math.Max(alpha, 0D)) + ")";
        }

        /// <summary>A w14 attribute, which has no namespace id of its own, read by its namespace URI.</summary>
        private static string? GetW14Attribute(OfficeXmlNode node, string localName) {
            if (node.IsNone) return null;
            foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                if (attribute.LocalName == localName && attribute.NamespaceUri == WordXml.W14) return attribute.Value;
            }
            return null;
        }

        private static long? GetW14Int64(OfficeXmlNode node, string localName) =>
            long.TryParse(GetW14Attribute(node, localName), NumberStyles.Integer, CultureInfo.InvariantCulture, out long value) ? value : null;

        private static string FormatTextEffectNumber(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);
    }
}
