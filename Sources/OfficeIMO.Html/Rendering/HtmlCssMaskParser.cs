namespace OfficeIMO.Html;

/// <summary>One CSS mask layer: a paint server or image placed like a background, and how it combines.</summary>
internal sealed record HtmlRenderMaskLayer(HtmlRenderBackgroundLayer? Image, string Composite, bool Luminance, string? Undrawn = null);

internal static class HtmlCssMaskParser {
    private static readonly string[] Defaults = { "none", "0% 0%", "auto", "repeat", "border-box", "border-box", "add", "match-source" };

    /// <summary>Splits a mask shorthand into the values of its longhands, in declaration order; null when invalid.</summary>
    internal static string[]? ExpandShorthand(string value) {
        IReadOnlyList<string> layers = HtmlRenderCssValues.SplitTopLevelCommas(value);
        if (layers.Count == 0) return null;
        var values = new string[Defaults.Length][];
        for (int index = 0; index < values.Length; index++) values[index] = new string[layers.Count];
        for (int layer = 0; layer < layers.Count; layer++) {
            string[]? parsed = ExpandLayer(layers[layer]);
            if (parsed == null) return null;
            for (int index = 0; index < parsed.Length; index++) values[index][layer] = parsed[index];
        }
        return values.Select(items => string.Join(", ", items)).ToArray();
    }

    private static string[]? ExpandLayer(string layer) {
        var result = (string[])Defaults.Clone();
        var position = new List<string>();
        var size = new List<string>();
        var repeat = new List<string>();
        var boxes = new List<string>();
        bool afterSlash = false, imageSet = false;
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(layer).SelectMany(SplitSlashes)) {
            string lower = token.ToLowerInvariant();
            if (token == "/") {
                if (afterSlash || position.Count == 0) return null;
                afterSlash = true;
            } else if (!imageSet && IsImage(lower)) {
                result[0] = token;
                imageSet = true;
            } else if (IsRepeat(lower)) repeat.Add(lower);
            else if (IsBox(lower) || lower == "no-clip") boxes.Add(lower);
            else if (IsComposite(lower)) result[6] = lower;
            else if (IsMode(lower)) result[7] = lower;
            else if (afterSlash && size.Count < 2 && IsSize(lower)) size.Add(lower);
            else if (!afterSlash && position.Count < 4 && IsPosition(lower)) position.Add(lower);
            else return null;
        }
        if (repeat.Count > 2 || boxes.Count > 2 || afterSlash && size.Count == 0) return null;
        if (position.Count > 0) result[1] = string.Join(" ", position);
        if (size.Count > 0) result[2] = string.Join(" ", size);
        if (repeat.Count > 0) result[3] = string.Join(" ", repeat);
        if (boxes.Count > 0) {
            result[4] = boxes[0] == "no-clip" ? "border-box" : boxes[0];
            result[5] = boxes[boxes.Count - 1];
        }
        return result;
    }

    /// <summary>Splits a token such as <c>center/cover</c> at its slash, but not the address of an image.</summary>
    private static IEnumerable<string> SplitSlashes(string value) {
        int depth = 0, start = 0;
        char quote = '\0';
        for (int index = 0; index < value.Length; index++) {
            char current = value[index];
            if (quote != '\0') {
                if (current == '\\') index++;
                else if (current == quote) quote = '\0';
            } else if (current is '"' or '\'') quote = current;
            else if (current == '(') depth++;
            else if (current == ')') depth--;
            else if (current == '/' && depth == 0) {
                if (index > start) yield return value.Substring(start, index - start);
                yield return "/";
                start = index + 1;
            }
        }
        if (start < value.Length) yield return value.Substring(start);
    }

    internal static bool IsSupportedLonghand(string name, string value) {
        IReadOnlyList<string> layers = HtmlRenderCssValues.SplitTopLevelCommas(value.Trim());
        if (layers.Count == 0) return false;
        foreach (string layer in layers) {
            string normalized = layer.Trim().ToLowerInvariant();
            IReadOnlyList<string> parts = HtmlRenderCssValues.SplitWhitespace(normalized);
            bool valid = name switch {
                "mask-image" => parts.Count == 1 && IsImage(normalized),
                "mask-position" => parts.Count is > 0 and <= 4 && parts.All(IsPosition),
                "mask-size" => parts.Count is 1 or 2 && parts.All(IsSize),
                "mask-repeat" => parts.Count is 1 or 2 && parts.All(IsRepeat),
                "mask-origin" => IsBox(normalized),
                "mask-clip" => IsBox(normalized) || normalized is "no-clip" or "text",
                "mask-composite" => IsComposite(normalized),
                "mask-mode" => IsMode(normalized),
                _ => false
            };
            if (!valid) return false;
        }
        return true;
    }

    private static bool IsImage(string value) => value == "none" || value.StartsWith("url(", StringComparison.Ordinal)
        || value.EndsWith(")", StringComparison.Ordinal) && value.IndexOf("gradient(", StringComparison.Ordinal) is >= 0 and <= 20;

    private static bool IsRepeat(string value) => value is "repeat" or "repeat-x" or "repeat-y" or "no-repeat" or "space" or "round";

    private static bool IsBox(string value) =>
        value is "border-box" or "padding-box" or "content-box" or "margin-box" or "fill-box" or "stroke-box" or "view-box";

    private static bool IsComposite(string value) => value is "add" or "subtract" or "intersect" or "exclude";

    private static bool IsMode(string value) => value is "alpha" or "luminance" or "match-source";

    private static bool IsSize(string value) => value is "auto" or "cover" or "contain" || IsLength(value);

    private static bool IsPosition(string value) => value is "left" or "right" or "top" or "bottom" or "center" || IsLength(value);

    private static bool IsLength(string value) =>
        HtmlRenderCssValues.HasExplicitLengthSyntax(value, allowPercentage: true, allowUnitlessZero: true)
        && HtmlRenderCssValues.TryLength(value, 100D, 16D, 16D, 100D, 100D, 100D, 100D, out _);
}
