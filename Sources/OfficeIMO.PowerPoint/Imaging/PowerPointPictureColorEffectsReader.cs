using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>Reads the colour changes of an <c>a:blip</c>.</summary>
    internal static class PowerPointPictureColorEffectsReader {
        private const int D = OfficeXmlNamespaces.DrawingML;

        /// <summary>
        /// The colour changes of a picture in document order. Effects that are not applied to pixels are added to
        /// <paramref name="unsupported"/> by name; the opacity in <c>alphaModFix</c> belongs to the caller.
        /// </summary>
        internal static OfficePictureColorEffects Read(OfficeXmlNode blip, Func<OfficeXmlNode, OfficeColor?> resolve, ICollection<string>? unsupported = null) {
            var effects = new OfficePictureColorEffects();
            foreach (OfficeXmlNode effect in blip.Children()) {
                if (effect.NamespaceId == D && effect.LocalName is not ("alphaModFix" or "extLst") && !TryAdd(effects, effect, resolve)) unsupported?.Add(effect.LocalName);
            }
            return effects;
        }

        private static bool TryAdd(OfficePictureColorEffects effects, OfficeXmlNode effect, Func<OfficeXmlNode, OfficeColor?> resolve) {
            switch (effect.LocalName) {
                case "lum":
                    effects.AddLuminance(Share(effect, "bright"), Share(effect, "contrast"));
                    return true;
                case "grayscl":
                    effects.AddGrayscale();
                    return true;
                case "biLevel":
                    effects.AddBlackAndWhite(Share(effect, "thresh"));
                    return true;
                case "duotone": {
                    OfficeXmlNode first = effect.FirstChild;
                    if (first.IsNone || resolve(first) is not { } dark || resolve(first.NextSibling) is not { } light) return false;
                    effects.AddDuotone(dark, light);
                    return true;
                }
                case "clrChange":
                    if (resolve(effect.Child(D, "clrFrom")) is not { } from || resolve(effect.Child(D, "clrTo")) is not { } to) return false;
                    effects.AddReplacement(from, to, effect.Attribute("useA") is not ("0" or "false"));
                    return true;
                case "clrRepl":
                    if (resolve(effect) is not { } solid) return false;
                    effects.AddSolid(solid);
                    return true;
                default:
                    return false;
            }
        }

        private static double Share(OfficeXmlNode effect, string name) => (OfficeDrawingColorTransforms.ParsePercentage(effect.Attribute(name)) ?? 0) / 100000D;
    }
}
