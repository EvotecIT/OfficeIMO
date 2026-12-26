namespace OfficeIMO.Html;

internal enum HtmlTextEmphasisShape {
    None,
    Dot,
    Circle,
    DoubleCircle,
    Triangle,
    Sesame,
    Text
}

/// <summary>A resolved emphasis mark: one of the CSS shapes, or a character of the document's own choice.</summary>
internal sealed record HtmlTextEmphasisMark(HtmlTextEmphasisShape Shape, bool Open, string Text);

internal static class HtmlCssTextEmphasisParser {
    internal static bool IsSupportedStyle(string value) =>
        value.Equals("none", StringComparison.OrdinalIgnoreCase) || TryParseStyle(value, vertical: false, out _);

    internal static bool IsSupportedPosition(string value) {
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value);
        if (tokens.Count == 1 && tokens[0] == "auto") return true;
        bool side = false, vertical = false;
        foreach (string token in tokens) {
            if (token is "over" or "under" && !side) side = true;
            else if (token is "left" or "right" && !vertical) vertical = true;
            else return false;
        }
        return side;
    }

    /// <summary>Parses a mark. The CSS default shape is a circle in horizontal text and a sesame in vertical text.</summary>
    internal static bool TryParseStyle(string value, bool vertical, out HtmlTextEmphasisMark? mark) {
        mark = null;
        string trimmed = value.Trim();
        if (trimmed.Length >= 2 && trimmed[0] is '"' or '\'' && trimmed[trimmed.Length - 1] == trimmed[0]) {
            // Only the first typographic character of a string marks the text.
            string text = HtmlCssEscapeDecoder.Decode(trimmed.Substring(1, trimmed.Length - 2));
            string? first = OfficeIMO.Drawing.OfficeTextElements.Enumerate(text).FirstOrDefault();
            if (string.IsNullOrWhiteSpace(first)) return false;
            mark = new HtmlTextEmphasisMark(HtmlTextEmphasisShape.Text, false, first!);
            return true;
        }
        bool fillSet = false, open = false;
        HtmlTextEmphasisShape shape = HtmlTextEmphasisShape.None;
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(trimmed.ToLowerInvariant());
        foreach (string token in tokens) {
            if (token is "filled" or "open" && !fillSet) {
                fillSet = true;
                open = token == "open";
                continue;
            }
            if (shape != HtmlTextEmphasisShape.None) return false;
            shape = token switch {
                "dot" => HtmlTextEmphasisShape.Dot,
                "circle" => HtmlTextEmphasisShape.Circle,
                "double-circle" => HtmlTextEmphasisShape.DoubleCircle,
                "triangle" => HtmlTextEmphasisShape.Triangle,
                "sesame" => HtmlTextEmphasisShape.Sesame,
                _ => HtmlTextEmphasisShape.None
            };
            if (shape == HtmlTextEmphasisShape.None) return false;
        }
        if (tokens.Count == 0) return false;
        if (shape == HtmlTextEmphasisShape.None) shape = vertical ? HtmlTextEmphasisShape.Sesame : HtmlTextEmphasisShape.Circle;
        mark = new HtmlTextEmphasisMark(shape, open, string.Empty);
        return true;
    }
}
