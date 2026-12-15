using System.Globalization;

namespace OfficeIMO.Word;

/// <summary>Reads and writes <see cref="global::OfficeIMO.OfficeLineSpacing"/> as Word's <c>w:line</c> and <c>w:lineRule</c>.</summary>
internal static class WordLineSpacing {
    /// <summary>Converts spacing to Word's native <c>w:line</c> value: 240ths of a line for multiples, twips for heights.</summary>
    internal static int ToNativeValue(this global::OfficeIMO.OfficeLineSpacing spacing) {
        if (spacing.Rule == global::OfficeIMO.OfficeLineSpacingRule.Multiple) {
            double multiple = spacing.MultipleValue ?? 0D;
            if (multiple > int.MaxValue / 240d)
                throw new ArgumentOutOfRangeException(nameof(spacing), "The multiple must fit Word's nonnegative line-spacing range.");
            return checked((int)Math.Round(multiple * 240d, MidpointRounding.AwayFromZero));
        }
        double twips = (spacing.Height ?? global::OfficeIMO.OfficeLength.Zero).ToTwips();
        if (twips > int.MaxValue)
            throw new ArgumentOutOfRangeException(nameof(spacing), "The height must fit Word's nonnegative line-spacing range.");
        return checked((int)twips);
    }

    /// <summary>Gets the Word <c>w:lineRule</c> token for a spacing rule.</summary>
    internal static string ToOpenXmlToken(this global::OfficeIMO.OfficeLineSpacingRule rule) => rule switch {
        global::OfficeIMO.OfficeLineSpacingRule.Exact => "exact",
        global::OfficeIMO.OfficeLineSpacingRule.AtLeast => "atLeast",
        _ => "auto"
    };

    /// <summary>Reads <c>w:spacing</c>'s <c>w:line</c> and <c>w:lineRule</c> as written; an unknown rule reads as no spacing.</summary>
    internal static global::OfficeIMO.OfficeLineSpacing? Read(string? lineText, string? rule) {
        if (!int.TryParse(lineText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int line) || line < 0)
            return null;
        if (rule == null || rule == "auto") return global::OfficeIMO.OfficeLineSpacing.Multiple(line / 240d);
        var height = global::OfficeIMO.OfficeLength.Emus(checked((long)line * 635));
        if (rule == "exact") return global::OfficeIMO.OfficeLineSpacing.Exact(height);
        if (rule == "atLeast") return global::OfficeIMO.OfficeLineSpacing.AtLeast(height);
        return null;
    }
}
