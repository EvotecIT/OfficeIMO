using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordImage {
    /// <summary>
    /// Gets or sets the picture opacity from 0 (transparent) to 1 (opaque), or <c>null</c> when the picture keeps its own alpha.
    /// A replaced alpha (<c>a:alphaRepl</c>) wins over a modulated one (<c>a:alphaModFix</c>) when reading; setting writes a modulated alpha.
    /// </summary>
    public double? Opacity {
        get {
            if (!Effect("alphaRepl").IsNone && FixedOpacity is int fixedPercent) return fixedPercent / 100D;
            return Transparency is int transparency ? (100 - transparency) / 100D : null;
        }
        set {
            if (value is < 0D or > 1D) throw new ArgumentOutOfRangeException(nameof(value), "Opacity must be between 0 and 1.");
            if (FixedOpacity.HasValue) FixedOpacity = null;
            Transparency = value.HasValue ? (int)Math.Round((1D - value.Value) * 100D, MidpointRounding.AwayFromZero) : null;
        }
    }

    /// <summary>Gets or sets the replaced alpha (<c>a:alphaRepl</c>) as a percentage.</summary>
    internal int? FixedOpacity {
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
        set => WriteEffectColor("alphaInv", _alphaInversionColorValue = WordNativeColor.From(value, _document).Rgb);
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
        set => WriteColorChange("clrFrom", "clrTo", WordNativeColor.From(value, _document).Rgb);
    }

    /// <summary>Gets or sets the replacement color in the color-change effect.</summary>
    public OfficeColor? ColorChangeTo {
        get => ReadEffectColor(Rgb(Effect("clrChange").Child(WordXml.A, "clrTo")));
        set => WriteColorChange("clrTo", "clrFrom", WordNativeColor.From(value, _document).Rgb);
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
        set => WriteEffectColor("clrRepl", _colorReplacementValue = WordNativeColor.From(value, _document).Rgb);
    }

    /// <summary>Gets or sets the first duotone color.</summary>
    public OfficeColor? DuotoneColor1 {
        get => ReadDuotoneColor(0);
        set => WriteDuotoneColor(0, value);
    }

    /// <summary>Gets or sets the second duotone color.</summary>
    public OfficeColor? DuotoneColor2 {
        get => ReadDuotoneColor(1);
        set => WriteDuotoneColor(1, value);
    }

    private OfficeColor? ReadDuotoneColor(int index) {
        OfficeXmlNode color = DuotoneColors(Effect("duotone")).Skip(index).FirstOrDefault();
        return color.Is(WordXml.A, "srgbClr") ? ReadEffectColor(color.Attribute("val")) : null;
    }

    private void WriteDuotoneColor(int index, OfficeColor? value) {
        if (!value.HasValue) {
            // The effect requires both endpoints. Keep the peer until both have been cleared.
            if (_clearedDuotoneColor == 1 - index || !DuotoneColors(Effect("duotone")).Skip(1).Any()) {
                EditEffect("duotone", keep: false);
                _clearedDuotoneColor = null;
            } else {
                _clearedDuotoneColor = index;
            }
            return;
        }

        string rgb = WordRunColor.Resolve(value.Value, _document).ToRgbHex();
        if (_clearedDuotoneColor == index) _clearedDuotoneColor = null;
        OfficeXmlNode duotone = EditEffect("duotone", keep: true);
        if (duotone.IsNone) return;
        List<OfficeXmlNode> colors = DuotoneColors(duotone).ToList();
        while (colors.Count < 2) {
            OfficeXmlNode color = WordParagraph.InsertBeforeTerminalExtension(duotone, duotone.CreateElement(WordXml.A, "srgbClr"));
            color.SetAttribute("val", colors.Count == 0 ? "000000" : "FFFFFF");
            colors.Add(color);
        }
        OfficeXmlNode previous = colors[index];
        OfficeXmlNode replacement = duotone.InsertBefore(duotone.CreateElement(WordXml.A, "srgbClr"), previous);
        replacement.SetAttribute("val", rgb);
        previous.Remove();
    }

    private static IEnumerable<OfficeXmlNode> DuotoneColors(OfficeXmlNode duotone) =>
        duotone.Elements().Where(node => node.NamespaceId == WordXml.A &&
            node.LocalName is "schemeClr" or "srgbClr" or "hslClr" or "sysClr" or "prstClr" or "scrgbClr");

    /// <summary>Gets or sets whether the image is displayed in grayscale.</summary>
    public bool? Grayscale {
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
