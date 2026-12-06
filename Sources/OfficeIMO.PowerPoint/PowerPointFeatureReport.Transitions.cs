using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private List<string> DescribeUnsupportedTransitionMarkup() =>
            Slides.SelectMany((slide, index) => EnumerateTransitionMarkup(slide.PartRef.Root)
                    .Where(HasUnsupportedTransitionMarkup)
                    .Select(transition => $"slide {index + 1}: unsupported transition markup {FormatTransitionMarkup(transition)}"))
                .ToList();

        private static string FormatTransitionMarkup(OfficeXmlNode transition) {
            string markup = Encoding.UTF8.GetString(transition.OuterXml());
            return XElement.Parse(markup).ToString(SaveOptions.DisableFormatting);
        }

        private static IEnumerable<OfficeXmlNode> EnumerateTransitionMarkup(OfficeXmlNode slide) {
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            OfficeXmlNode direct = slide.Child(FeaturePresentation, "transition");
            if (direct.Exists) yield return direct;

            // This inspection reports preservation-only content in both representations.
            foreach (OfficeXmlNode alternate in slide.Children(mc, "AlternateContent")) {
                foreach (OfficeXmlNode choice in alternate.Children(mc, "Choice")) {
                    foreach (OfficeXmlNode transition in choice.Children(FeaturePresentation, "transition")) yield return transition;
                }
                foreach (OfficeXmlNode transition in alternate.Child(mc, "Fallback").Children(FeaturePresentation, "transition")) yield return transition;
            }
        }

        private static bool HasUnsupportedTransitionMarkup(OfficeXmlNode transition) {
            if (transition.Attributes().Any(IsUnsupportedTransitionAttribute)) return true;
            foreach (OfficeXmlNode node in transition.Children()) {
                if (node.Is(FeaturePresentation, "sndAc")) {
                    if (!IsSupportedTransitionSoundAction(node)) return true;
                } else if (!IsMappedTransitionEffectElement(node) ||
                           node.Attributes().Any(attribute => IsUnsupportedTransitionEffectAttribute(node, attribute))) {
                    return true;
                }
            }
            return false;
        }

        private static bool IsSupportedTransitionSoundAction(OfficeXmlNode sound) {
            OfficeXmlNode action = sound.FirstChild;
            if (action.IsNone || action.NextSibling.Exists) return false;
            if (action.Is(FeaturePresentation, "endSnd")) return true;
            OfficeXmlNode payload = action.FirstChild;
            return action.Is(FeaturePresentation, "stSnd") && payload.Is(FeaturePresentation, "snd") && payload.NextSibling.IsNone;
        }

        private static bool IsMappedTransitionEffectElement(OfficeXmlNode element) {
            if (string.Equals(element.LocalName, "prstTrans", StringComparison.OrdinalIgnoreCase)) {
                return string.Equals(element.NamespaceUri, "http://schemas.microsoft.com/office/powerpoint/2012/main", StringComparison.OrdinalIgnoreCase)
                    && string.Equals(element.Attribute("prst"), "morph", StringComparison.OrdinalIgnoreCase);
            }

            var supportedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
                "blinds",
                "checker",
                "circle",
                "comb",
                "cover",
                "cut",
                "diamond",
                "dissolve",
                "fade",
                "ferris",
                "flash",
                "morph",
                "newsflash",
                "plus",
                "prism",
                "pull",
                "push",
                "random",
                "randomBar",
                "split",
                "strips",
                "wedge",
                "wheel",
                "warp",
                "wipe",
                "zoom"
            };

            return supportedNames.Contains(element.LocalName);
        }

        private static bool IsUnsupportedTransitionAttribute(OfficeXmlAttribute attribute) {
            var supportedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
                "advClick",
                "advTm",
                "dur",
                "spd"
            };

            return !supportedNames.Contains(attribute.LocalName);
        }

        private static bool IsUnsupportedTransitionEffectAttribute(OfficeXmlNode element, OfficeXmlAttribute attribute) {
            var supportedNames = GetSupportedTransitionEffectAttributes(element);
            return !supportedNames.Contains(attribute.LocalName);
        }

        private static HashSet<string> GetSupportedTransitionEffectAttributes(OfficeXmlNode element) {
            switch (element.LocalName) {
                case "blinds":
                case "checker":
                case "comb":
                case "cover":
                case "ferris":
                case "pull":
                case "push":
                case "randomBar":
                case "strips":
                case "warp":
                case "wipe":
                case "zoom":
                    return new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "dir" };
                case "split":
                    return new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "dir", "orient" };
                case "cut":
                case "fade":
                    return new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "thruBlk" };
                case "wheel":
                    return new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "spokes" };
                case "prism":
                    return new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "isContent" };
                case "morph":
                    return new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "option" };
                case "prstTrans":
                    return new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "prst" };
                default:
                    return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            }
        }

    }
}
