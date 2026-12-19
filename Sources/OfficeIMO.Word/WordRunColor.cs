using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

/// <summary>The attributes a WordprocessingML color takes: a literal value and, for a theme color, the slot it follows.</summary>
internal readonly struct WordNativeColor {
    private WordNativeColor(string rgb, string? themeToken) {
        Rgb = rgb;
        ThemeToken = themeToken;
    }

    /// <summary>The literal value, or null when there is no color.</summary>
    internal string? Rgb { get; }

    /// <summary>The theme slot, or null for a literal or status color.</summary>
    internal string? ThemeToken { get; }

    /// <summary>Resolves <paramref name="color"/> against the document's theme. Call it before taking the node to write, because it reads the theme part.</summary>
    internal static WordNativeColor From(OfficeColor? color, WordDocument? document) => color is OfficeColor value
        ? new WordNativeColor(WordRunColor.Resolve(value, document).ToRgbHex(), WordRunColor.ThemeColorToken(value)) : default;

    /// <summary>Writes the color to a border, background, shading or text color, replacing any earlier theme reference.</summary>
    /// <param name="node">The element that carries the color.</param>
    /// <param name="attribute"><c>fill</c> for a shading fill, <c>val</c> for a text color, otherwise <c>color</c>.</param>
    internal void WriteTo(OfficeXmlNode node, string attribute) {
        const int W = OfficeXmlNamespaces.WordprocessingML;
        bool fill = attribute == "fill";
        node.SetAttribute(W, attribute, Rgb);
        node.SetAttribute(W, fill ? "themeFill" : "themeColor", ThemeToken);
        node.SetAttribute(W, fill ? "themeFillTint" : "themeTint", null);
        node.SetAttribute(W, fill ? "themeFillShade" : "themeShade", null);
    }
}

/// <summary>Maps authoring colors to native Word theme references and their literal fallback.</summary>
internal static class WordRunColor {
    internal static OfficeColor Resolve(OfficeColor color, WordDocument? document) {
        if (!color.IsThemeRole) return color;
        OfficeXmlNode scheme = document == null ? default : WordRunFormatting.ReadColorScheme(document);
        return Resolve(color, scheme, document?.EffectiveCreationTheme ?? OfficeTheme.Default);
    }

    /// <summary>Resolves retained native color context without requiring an open package.</summary>
    internal static OfficeColor Resolve(OfficeColor color, OfficeXmlNode scheme, OfficeTheme theme) =>
        !color.IsThemeRole ? color : OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, color.ThemeSlot) ?? color.Resolve(theme);

    /// <summary>The <c>w:themeColor</c> token for a theme colour, or null for a literal colour.</summary>
    internal static string? ThemeColorToken(OfficeColor color) => color.ThemeSlot == null ? null : color.Role switch {
        OfficeColorRole.Accent1 => "accent1",
        OfficeColorRole.Accent2 => "accent2",
        OfficeColorRole.Accent3 => "accent3",
        OfficeColorRole.Accent4 => "accent4",
        OfficeColorRole.Accent5 => "accent5",
        OfficeColorRole.Accent6 => "accent6",
        OfficeColorRole.Text => "dark1",
        OfficeColorRole.TextMuted => "dark2",
        OfficeColorRole.Background => "light1",
        OfficeColorRole.Background2 => "light2",
        OfficeColorRole.Hyperlink => "hyperlink",
        OfficeColorRole.FollowedHyperlink => "followedHyperlink",
        _ => "none"
    };

    /// <summary>Reads a <c>w:color</c> element from its attributes: a theme slot without tint or shade, else its value.</summary>
    internal static OfficeColor? Read(string? themeColor, bool hasThemeTint, bool hasThemeShade, string? value) {
        if (themeColor != null && !hasThemeTint && !hasThemeShade) {
            OfficeColor? role = ReadRole(themeColor);
            if (role.HasValue) return role;
        }
        return OfficeColor.TryParse(value, OfficeColorSyntax.Hex, out var color) ? color : null;
    }

    internal static OfficeColor? ReadRole(string? slot) => slot switch {
        "accent1" => OfficeColor.Accent1, "accent2" => OfficeColor.Accent2,
        "accent3" => OfficeColor.Accent3, "accent4" => OfficeColor.Accent4,
        "accent5" => OfficeColor.Accent5, "accent6" => OfficeColor.Accent6,
        "dark1" or "dk1" => OfficeColor.Text, "dark2" or "dk2" => OfficeColor.TextMuted,
        "light1" or "lt1" => OfficeColor.Background, "light2" or "lt2" => OfficeColor.Background2,
        "hyperlink" or "hlink" => OfficeColor.Hyperlink,
        "followedHyperlink" or "folHlink" => OfficeColor.FollowedHyperlink,
        _ => null
    };
}
