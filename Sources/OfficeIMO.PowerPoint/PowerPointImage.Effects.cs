using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public partial class PowerPointImage {
        private const int Drawing = OfficeXmlNamespaces.DrawingML;

        /// <summary>
        /// Gets or sets the luminance brightness adjustment as a percentage
        /// from -100 through 100, or <see langword="null"/> when omitted.
        /// </summary>
        public int? LuminanceBrightness {
            get => ImageBlip.Child(Drawing, "lum").Int32Attribute("bright") / 1000;
            set {
                ValidateEffectPercent(value, nameof(LuminanceBrightness));
                UpdateLuminance(value, LuminanceContrast);
            }
        }

        /// <summary>
        /// Gets or sets the luminance contrast adjustment as a percentage
        /// from -100 through 100, or <see langword="null"/> when omitted.
        /// </summary>
        public int? LuminanceContrast {
            get => ImageBlip.Child(Drawing, "lum").Int32Attribute("contrast") / 1000;
            set {
                ValidateEffectPercent(value, nameof(LuminanceContrast));
                UpdateLuminance(LuminanceBrightness, value);
            }
        }

        /// <summary>Gets or sets whether the picture uses grayscale display.</summary>
        public bool Grayscale {
            get => ImageBlip.Child(Drawing, "grayscl").Exists;
            set {
                OfficeXmlNode blip = GetRequiredBlip();
                OfficeXmlNode grayscale = blip.Child(Drawing, "grayscl");
                if (value == grayscale.Exists) return;
                if (value) InsertEffect(blip, blip.CreateElement(Drawing, "grayscl"));
                else grayscale.Remove();
                OwnerPartRef.MarkEdited();
            }
        }

        /// <summary>
        /// Gets or sets the black-and-white threshold as a percentage from
        /// 0 through 100, or <see langword="null"/> to disable bi-level
        /// display. Binary PowerPoint supports the classic value 50.
        /// </summary>
        public int? BlackWhiteThreshold {
            get => ImageBlip.Child(Drawing, "biLevel").Int32Attribute("thresh") / 1000;
            set {
                if (value is < 0 or > 100) {
                    throw new ArgumentOutOfRangeException(nameof(value),
                        "Threshold must be between 0 and 100.");
                }
                OfficeXmlNode blip = GetRequiredBlip();
                OfficeXmlNode biLevel = blip.Child(Drawing, "biLevel");
                if (!value.HasValue) {
                    if (biLevel.IsNone) return;
                    biLevel.Remove();
                } else {
                    bool add = biLevel.IsNone;
                    if (add) biLevel = blip.CreateElement(Drawing, "biLevel");
                    biLevel.SetInt32Attribute("thresh", value.Value * 1000);
                    if (add) InsertEffect(blip, biLevel);
                }
                OwnerPartRef.MarkEdited();
            }
        }

        /// <summary>
        /// Gets or sets the RGB color that becomes fully transparent, or
        /// <see langword="null"/> to disable transparent-color replacement.
        /// </summary>
        public OfficeColor? TransparentColor {
            get {
                OfficeXmlNode change = ImageBlip.Child(Drawing, "clrChange");
                OfficeXmlNode from = change.Child(Drawing, "clrFrom").Child(Drawing, "srgbClr");
                OfficeXmlNode to = change.Child(Drawing, "clrTo").Child(Drawing, "srgbClr");
                string? rgb = from.Attribute("val");
                if (rgb == null || from.FirstChild.Exists || to.Children().Count != 1
                    || !string.Equals(rgb, to.Attribute("val"), StringComparison.OrdinalIgnoreCase)
                    || to.Child(Drawing, "alpha").Int32Attribute("val") != 0
                    || !OfficeColor.TryParse(rgb, out OfficeColor color)) {
                    return null;
                }
                return color;
            }
            set {
                OfficeXmlNode blip = GetRequiredBlip();
                OfficeXmlNode change = blip.Child(Drawing, "clrChange");
                if (!value.HasValue) {
                    if (change.IsNone) return;
                    change.Remove();
                } else {
                    bool add = change.IsNone;
                    if (add) change = blip.CreateElement(Drawing, "clrChange");
                    ClearEffectChildren(change);
                    string rgb = EffectRgb(value.Value);
                    OfficeXmlNode source = change.Append(change.CreateElement(Drawing, "clrFrom"));
                    source.Append(source.CreateElement(Drawing, "srgbClr")).SetAttribute("val", rgb);
                    OfficeXmlNode target = change.Append(change.CreateElement(Drawing, "clrTo"));
                    OfficeXmlNode targetRgb = target.Append(target.CreateElement(Drawing, "srgbClr"));
                    targetRgb.SetAttribute("val", rgb);
                    targetRgb.Append(targetRgb.CreateElement(Drawing, "alpha")).SetInt32Attribute("val", 0);
                    if (add) InsertEffect(blip, change);
                }
                OwnerPartRef.MarkEdited();
            }
        }

        // Picture effects hold literal colors, so a theme role is written as its color in the theme the slide uses.
        private string EffectRgb(OfficeColor color) =>
            (color.IsThemeRole ? color.Resolve(PowerPointDrawingColor.ThemeFor(OwnerPartRef, OwnerSlide)) : color).ToRgbHex();

        /// <summary>
        /// Gets or sets the RGB color used to recolor the entire picture, or
        /// <see langword="null"/> to disable recoloring.
        /// </summary>
        public OfficeColor? RecolorColor {
            get {
                OfficeXmlNode replacement = ImageBlip.Child(Drawing, "clrRepl");
                OfficeXmlNode rgb = replacement.Child(Drawing, "srgbClr");
                string? value = replacement.Children().Count == 1 && rgb.FirstChild.IsNone
                    ? rgb.Attribute("val")
                    : null;
                return OfficeColor.TryParse(value, out OfficeColor color) ? color : null;
            }
            set {
                OfficeXmlNode blip = GetRequiredBlip();
                OfficeXmlNode replacement = blip.Child(Drawing, "clrRepl");
                if (!value.HasValue) {
                    if (replacement.IsNone) return;
                    replacement.Remove();
                } else {
                    bool add = replacement.IsNone;
                    if (add) replacement = blip.CreateElement(Drawing, "clrRepl");
                    ClearEffectChildren(replacement);
                    replacement.Append(replacement.CreateElement(Drawing, "srgbClr"))
                        .SetAttribute("val", EffectRgb(value.Value));
                    if (add) InsertEffect(blip, replacement);
                }
                OwnerPartRef.MarkEdited();
            }
        }

        /// <summary>
        /// Removes the luminance, grayscale, bi-level, transparent-color,
        /// and whole-picture recolor effects supported by binary PowerPoint.
        /// </summary>
        public void ResetClassicEffects() {
            OfficeXmlNode blip = GetRequiredBlip();
            blip.RemoveChildren(Drawing, "lum");
            blip.RemoveChildren(Drawing, "grayscl");
            blip.RemoveChildren(Drawing, "biLevel");
            blip.RemoveChildren(Drawing, "clrChange");
            blip.RemoveChildren(Drawing, "clrRepl");
            OwnerPartRef.MarkEdited();
        }

        private void UpdateLuminance(int? brightness, int? contrast) {
            OfficeXmlNode blip = GetRequiredBlip();
            OfficeXmlNode luminance = blip.Child(Drawing, "lum");
            if (!brightness.HasValue && !contrast.HasValue) {
                if (luminance.IsNone) return;
                luminance.Remove();
            } else {
                bool add = luminance.IsNone;
                if (add) luminance = blip.CreateElement(Drawing, "lum");
                luminance.SetInt32Attribute("bright", brightness * 1000);
                luminance.SetInt32Attribute("contrast", contrast * 1000);
                if (add) InsertEffect(blip, luminance);
            }
            OwnerPartRef.MarkEdited();
        }

        private OfficeXmlNode GetRequiredBlip() => ImageBlip is { Exists: true } blip
            ? blip
            : throw new InvalidOperationException("The picture has no DrawingML image reference.");

        private static void InsertEffect(OfficeXmlNode blip, OfficeXmlNode effect) =>
            blip.InsertBefore(effect, PowerPointSlide.FindTerminalExtension(blip, Drawing));

        private static void ClearEffectChildren(OfficeXmlNode effect) {
            while (effect.FirstChild is { Exists: true } child) child.Remove();
        }

        private static void ValidateEffectPercent(int? value, string parameterName) {
            if (value is < -100 or > 100) {
                throw new ArgumentOutOfRangeException(parameterName,
                    "The picture adjustment must be between -100 and 100.");
            }
        }
    }
}
