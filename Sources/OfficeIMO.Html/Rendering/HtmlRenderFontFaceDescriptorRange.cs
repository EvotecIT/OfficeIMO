using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// The weights, widths and slant that one CSS <c>@font-face</c> rule declares. A variable font can declare
/// a range for each, such as <c>font-weight: 100 900</c>, and then serves every value inside it.
/// </summary>
internal readonly struct HtmlRenderFontFaceDescriptorRange {
    private readonly (double Minimum, double Maximum) _weight;
    private readonly (double Minimum, double Maximum) _stretch;
    private readonly (double Minimum, double Maximum) _angle;
    private readonly OfficeFontSlant _slant;

    private HtmlRenderFontFaceDescriptorRange((double, double) weight, (double, double) stretch,
        OfficeFontSlant slant, (double, double) angle) {
        _weight = weight;
        _stretch = stretch;
        _slant = slant;
        _angle = angle;
    }

    /// <summary>Whether the rule serves more than one weight, width or angle.</summary>
    internal bool IsRange => _weight.Minimum < _weight.Maximum || _stretch.Minimum < _stretch.Maximum
        || _angle.Minimum < _angle.Maximum;

    /// <summary>Returns the face this rule supplies for a requested style, clamped to the declared ranges.</summary>
    internal OfficeFontFaceDescriptor Select(OfficeFontFaceDescriptor requested) {
        OfficeFontSlant slant = _slant;
        double angle = _angle.Minimum;
        if (_angle.Minimum < _angle.Maximum) {
            // CSS matches upright text at 0 degrees and italic text at 14 degrees of an oblique range.
            angle = Clamp(_angle, requested.Slant switch {
                OfficeFontSlant.Normal => 0D,
                OfficeFontSlant.Italic => 14D,
                _ => requested.ObliqueAngleDegrees
            });
            if (angle == 0D && requested.Slant == OfficeFontSlant.Normal) slant = OfficeFontSlant.Normal;
        }
        return new OfficeFontFaceDescriptor((int)Clamp(_weight, requested.Weight), Clamp(_stretch, requested.StretchPercent), slant, angle);
    }

    internal static bool TryParse(string? weight, string? stretch, string? style, out HtmlRenderFontFaceDescriptorRange range) {
        range = default;
        if (!TryParsePair(weight, TryWeight, 400D, out (double, double) weights)
            || !TryParsePair(stretch, TryStretch, 100D, out (double, double) stretches)
            || !TryParseStyle(style, out OfficeFontSlant slant, out (double, double) angles)) return false;
        range = new HtmlRenderFontFaceDescriptorRange(weights, stretches, slant, angles);
        return true;
    }

    private static double Clamp((double Minimum, double Maximum) range, double value) =>
        Math.Min(range.Maximum, Math.Max(range.Minimum, value));

    private static bool TryParseStyle(string? value, out OfficeFontSlant slant, out (double, double) angles) {
        string normalized = (value ?? string.Empty).Trim().ToLowerInvariant();
        angles = (0D, 0D);
        slant = normalized == "italic" ? OfficeFontSlant.Italic : OfficeFontSlant.Normal;
        if (normalized is "" or "normal" or "italic") return true;
        if (!normalized.StartsWith("oblique", StringComparison.Ordinal)) return false;
        slant = OfficeFontSlant.Oblique;
        return TryParsePair(normalized.Substring("oblique".Length), TryAngle, 14D, out angles);
    }

    private delegate bool TryParseValue(string text, out double value);

    // One value, or the two ends of a range in either order.
    private static bool TryParsePair(string? value, TryParseValue parse, double initial, out (double, double) range) {
        string[] parts = (value ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        range = (initial, initial);
        if (parts.Length == 0) return true;
        if (parts.Length > 2 || !parse(parts[0], out double first)) return false;
        double second = first;
        if (parts.Length == 2 && !parse(parts[1], out second)) return false;
        range = (Math.Min(first, second), Math.Max(first, second));
        return true;
    }

    private static bool TryWeight(string text, out double value) {
        value = 0D;
        // These keywords depend on an inherited value, which a font-face rule does not have.
        if (IsRelative(text) || !OfficeFontFaceCssParser.TryWeight(text, 400, out int weight)) return false;
        value = weight;
        return true;
    }

    private static bool TryStretch(string text, out double value) {
        value = 0D;
        return !IsRelative(text) && OfficeFontFaceCssParser.TryStretch(text, 100D, out value);
    }

    private static bool TryAngle(string text, out double value) =>
        OfficeFontFaceCssParser.TrySlant("oblique " + text, OfficeFontFaceDescriptor.Regular, out _, out value);

    private static bool IsRelative(string text) =>
        text.ToLowerInvariant() is "inherit" or "bolder" or "lighter" or "wider" or "narrower";
}
