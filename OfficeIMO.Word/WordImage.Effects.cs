using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordImage {
    /// <summary>Gets or sets the fixed image opacity as a percentage.</summary>
    public int? FixedOpacity {
        get => _fixedOpacity = Effect("alphaRepl").Int32Attribute("a") / 1000;
        set {
            if (value is < 0 or > 100) throw new ArgumentOutOfRangeException(nameof(value), "Opacity must be between 0 and 100.");
            _fixedOpacity = value;
            WriteEffectNumber("alphaRepl", "a", value * 1000);
        }
    }

    /// <summary>Gets or sets the color used when inverting alpha.</summary>
    public OfficeColor? AlphaInversionColor {
        get => ReadEffectColor(_alphaInversionColorValue = Rgb(Effect("alphaInv")));
        set => WriteEffectColor("alphaInv", _alphaInversionColorValue = value?.ToRgbHex());
    }

    /// <summary>Gets or sets the threshold for the black-and-white effect as a percentage.</summary>
    public int? BlackWhiteThreshold {
        get => _blackWhiteThreshold = Effect("biLevel").Int32Attribute("thresh") / 1000;
        set {
            if (value is < 0 or > 100) throw new ArgumentOutOfRangeException(nameof(value), "Threshold must be between 0 and 100.");
            _blackWhiteThreshold = value;
            WriteEffectNumber("biLevel", "thresh", value * 1000);
        }
    }

    /// <summary>Gets or sets the image blur radius.</summary>
    public OfficeLength? BlurRadius {
        get {
            long? radius = Effect("blur").Int64Attribute("rad");
            _blurRadius = (int?)radius;
            return radius.HasValue ? OfficeLength.Emus(radius.Value) : null;
        }
        set {
            _blurRadius = value.HasValue ? checked((int)value.Value.ToEmus()) : null;
            _blurGrow = Effect("blur").BooleanAttribute("grow");
            WriteBlur();
        }
    }

    /// <summary>Gets or sets whether the blur grows the image's bounds.</summary>
    public bool? BlurGrow {
        get => _blurGrow = Effect("blur").BooleanAttribute("grow");
        set {
            _blurGrow = value;
            _blurRadius = (int?)Effect("blur").Int64Attribute("rad");
            WriteBlur();
        }
    }

    private void WriteBlur() {
        OfficeXmlNode blur = EditEffect("blur", _blurRadius.HasValue || _blurGrow.HasValue);
        if (blur.IsNone) return;
        blur.SetInt64Attribute("rad", _blurRadius);
        blur.SetBooleanAttribute("grow", _blurGrow ?? false);
    }

    /// <summary>Gets or sets the source color to change.</summary>
    public OfficeColor? ColorChangeFrom {
        get => ReadEffectColor(Rgb(Effect("clrChange").Child(WordXml.A, "clrFrom")));
        set => WriteColorChange("clrFrom", "clrTo", value?.ToRgbHex());
    }

    /// <summary>Gets or sets the replacement color in the color-change effect.</summary>
    public OfficeColor? ColorChangeTo {
        get => ReadEffectColor(Rgb(Effect("clrChange").Child(WordXml.A, "clrTo")));
        set => WriteColorChange("clrTo", "clrFrom", value?.ToRgbHex());
    }

    private void WriteColorChange(string side, string peer, string? color) {
        if (color == null) {
            // A color change has two required endpoints. Keep the pair until both have been cleared.
            if (_clearedColorChangeSide == peer || Effect("clrChange").Child(WordXml.A, peer).IsNone) {
                EditEffect("clrChange", keep: false);
                _clearedColorChangeSide = null;
            } else {
                _clearedColorChangeSide = side;
            }
            return;
        }
        if (_clearedColorChangeSide == side) _clearedColorChangeSide = null;
        OfficeXmlNode change = EditEffect("clrChange", keep: true);
        if (change.IsNone) return;
        OfficeXmlNode container = change.Child(WordXml.A, side);
        if (container.IsNone) container = change.InsertBefore(change.CreateElement(WordXml.A, side),
            side == "clrFrom" ? change.Child(WordXml.A, peer) : default);
        WriteRgb(container, color);
    }

    /// <summary>Gets or sets the color used by the color-replacement effect.</summary>
    public OfficeColor? ColorReplacement {
        get => ReadEffectColor(_colorReplacementValue = Rgb(Effect("clrRepl")));
        set => WriteEffectColor("clrRepl", _colorReplacementValue = value?.ToRgbHex());
    }

    /// <summary>Gets or sets the first duotone color.</summary>
    public OfficeColor? DuotoneColor1 {
        get => ReadEffectColor(_duotoneColor1Value = Rgb(Effect("duotone")));
        set {
            _duotoneColor1Value = value?.ToRgbHex();
            _duotoneColor2Value = Effect("duotone").Elements(WordXml.A, "srgbClr").Skip(1)
                .FirstOrDefault().Attribute("val") ?? _duotoneColor2Value;
            WriteDuotone();
        }
    }

    /// <summary>Gets or sets the second duotone color.</summary>
    public OfficeColor? DuotoneColor2 {
        get => ReadEffectColor(_duotoneColor2Value =
            Effect("duotone").Elements(WordXml.A, "srgbClr").Skip(1).FirstOrDefault().Attribute("val"));
        set {
            _duotoneColor2Value = value?.ToRgbHex();
            _duotoneColor1Value = Rgb(Effect("duotone")) ?? _duotoneColor1Value;
            WriteDuotone();
        }
    }

    private void WriteDuotone() {
        OfficeXmlNode duotone = EditEffect("duotone", _duotoneColor1Value != null || _duotoneColor2Value != null);
        if (duotone.IsNone) return;
        foreach (OfficeXmlNode child in duotone.Elements().Where(child => child.LocalName != "extLst").ToList()) child.Remove();
        if (_duotoneColor1Value != null) AppendRgb(duotone, _duotoneColor1Value);
        if (_duotoneColor2Value != null) AppendRgb(duotone, _duotoneColor2Value);
    }

    /// <summary>Gets or sets whether the image is displayed in grayscale.</summary>
    public bool? GrayScale {
        get => _grayScale = !Effect("grayscl").IsNone;
        set {
            _grayScale = value;
            EditEffect("grayscl", value == true);
        }
    }

    /// <summary>Gets or sets the brightness adjustment.</summary>
    public int? LuminanceBrightness {
        get => Effect("lum").Int32Attribute("bright") / 1000;
        set => WritePairedEffectNumber("lum", "bright", value * 1000);
    }

    /// <summary>Gets or sets the contrast adjustment.</summary>
    public int? LuminanceContrast {
        get => Effect("lum").Int32Attribute("contrast") / 1000;
        set => WritePairedEffectNumber("lum", "contrast", value * 1000);
    }

    /// <summary>Gets or sets the tint amount.</summary>
    public int? TintAmount {
        get => Effect("tint").Int32Attribute("amt") / 1000;
        set => WritePairedEffectNumber("tint", "amt", value * 1000);
    }

    /// <summary>Gets or sets the tint hue in degrees.</summary>
    public int? TintHue {
        get => Effect("tint").Int32Attribute("hue") / 60000;
        set => WritePairedEffectNumber("tint", "hue", value * 60000);
    }

    private void WritePairedEffectNumber(string name, string attribute, int? value) {
        OfficeXmlNode current = Effect(name);
        OfficeXmlNode effect = EditEffect(name, value.HasValue || !current.IsNone);
        if (effect.IsNone) return;
        effect.SetInt32Attribute(attribute, value);
        if (!effect.HasAttributes && !effect.HasChildren()) effect.Remove();
    }

    private OfficeXmlNode Effect(string name) => ImageBlipNode.Child(WordXml.A, name);

    private OfficeXmlNode EditEffect(string name, bool keep) {
        OfficeXmlNode blip = ImageBlipNode;
        if (blip.IsNone) return default;
        OfficeXmlNode effect = blip.Child(WordXml.A, name);
        if (!keep) {
            if (!effect.IsNone) {
                effect.Remove();
                MarkImageChanged();
            }
            return default;
        }
        MarkImageChanged();
        if (!effect.IsNone) return effect;
        OfficeXmlNode extension = blip.Child(WordXml.A, "extLst");
        return blip.InsertBefore(blip.CreateElement(WordXml.A, name), extension);
    }

    private void WriteEffectNumber(string name, string attribute, int? value) {
        OfficeXmlNode effect = EditEffect(name, value.HasValue);
        if (!effect.IsNone) effect.SetInt32Attribute(attribute, value);
    }

    private void WriteEffectColor(string name, string? value) {
        OfficeXmlNode effect = EditEffect(name, value != null);
        if (!effect.IsNone) WriteRgb(effect, value!);
    }

    private static void WriteRgb(OfficeXmlNode parent, string value) {
        OfficeXmlNode rgb = parent.Child(WordXml.A, "srgbClr");
        if (!rgb.IsNone) {
            rgb.SetAttribute("val", value);
        } else {
            foreach (OfficeXmlNode child in parent.Elements().Where(child => child.LocalName != "extLst").ToList()) child.Remove();
            AppendRgb(parent, value);
        }
    }

    private static void AppendRgb(OfficeXmlNode parent, string value) =>
        WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(WordXml.A, "srgbClr")).SetAttribute("val", value);

    private static string? Rgb(OfficeXmlNode element) => element.Child(WordXml.A, "srgbClr").Attribute("val");

    private static OfficeColor? ReadEffectColor(string? value) => value == null ? null : Helpers.ParseColor(value);
}
