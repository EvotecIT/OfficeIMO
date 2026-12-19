using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointEffectiveRunStyleResolver {
        /// <summary>Resolves bullet paint separately from the body, honoring an explicit return to text color.</summary>
        internal static OfficeColor ResolveBulletColorForExport(PowerPointParagraph paragraph,
            PowerPointTextBox textBox, OfficeColor textColor) {
            List<OfficeXmlNode> sources = ParagraphPropertySources(paragraph, textBox);
            return ResolveBulletColor(sources, color => ResolveTextColorElementForExport(color, textBox), textColor);
        }

        private static OfficeColor ResolveBulletColor(IEnumerable<OfficeXmlNode> sources,
            Func<OfficeXmlNode, OfficeColor?> resolve, OfficeColor textColor) {
            foreach (OfficeXmlNode source in sources) {
                if (source.Child(Drawing, "buClrTx").Exists) return textColor;
                if (source.Child(Drawing, "buClr") is { Exists: true } bullet && resolve(bullet) is { } color) return color;
            }

            return textColor;
        }
    }
}
