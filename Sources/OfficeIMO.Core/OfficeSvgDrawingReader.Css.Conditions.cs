using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const int MaximumSvgCssConditionDepth = 16;
    private const int MaximumSvgCssConditionLength = 4096;

    /// <summary>The size of the picture that media queries test, or NaN when it is not known.</summary>
    private readonly struct SvgCssMedia {
        internal SvgCssMedia(double width, double height) {
            Width = width;
            Height = height;
        }

        internal double Width { get; }
        internal double Height { get; }
    }

    /// <summary>Whether a media query list applies to a picture on a page or screen in the light colour scheme. Null means that it has a part that is not known here.</summary>
    private static bool? MatchesSvgMediaQuery(string queries, SvgCssMedia media) {
        bool? result = false;
        foreach (string query in SplitSvgCssTopLevel(queries, ',')) {
            result = SvgCssOr(result, MatchesOne(TrimSvgCssWhitespace(query).ToLowerInvariant()));
            if (result == true) return true;
        }
        return result;

        bool? MatchesOne(string query) {
            if (query.Length == 0) return true;
            bool negated = false;
            string rest = query;
            if (TakeSvgCssKeyword(ref rest, "only")) {
            } else if (TakeSvgCssKeyword(ref rest, "not")) {
                if (rest.StartsWith("(", StringComparison.Ordinal)) return SvgCssNot(EvaluateSvgCssCondition(rest, 0, Feature));
                negated = true;
            }
            if (rest.StartsWith("(", StringComparison.Ordinal)) return EvaluateSvgCssCondition(rest, 0, Feature);
            int end = 0;
            while (end < rest.Length && !IsSvgCssWhitespace(rest[end]) && rest[end] != '(') end++;
            string type = rest.Substring(0, end);
            rest = TrimSvgCssWhitespace(rest.Substring(end));
            bool? matches = type is "all" or "screen";
            if (rest.Length > 0) matches = TakeSvgCssKeyword(ref rest, "and") ? SvgCssAnd(matches, EvaluateSvgCssCondition(rest, 0, Feature)) : false;
            return negated ? SvgCssNot(matches) : matches;
        }

        bool? Feature(string text) {
            int colon = text.IndexOf(':');
            if (colon < 0) return Range(text);
            string name = text.Substring(0, colon).Trim(), value = text.Substring(colon + 1).Trim();
            switch (name) {
                case "prefers-color-scheme": return value == "light";
                case "prefers-reduced-motion":
                case "prefers-reduced-transparency":
                case "prefers-contrast": return value == "no-preference";
                case "forced-colors": return value == "none";
                case "orientation": return double.IsNaN(media.Width) ? null : value == (media.Height >= media.Width ? "portrait" : "landscape");
                case "width": return Compare(media.Width, "=", value);
                case "min-width": return Compare(media.Width, ">=", value);
                case "max-width": return Compare(media.Width, "<=", value);
                case "height": return Compare(media.Height, "=", value);
                case "min-height": return Compare(media.Height, ">=", value);
                case "max-height": return Compare(media.Height, "<=", value);
                default: return null;
            }
        }

        bool? Range(string text) {
            int start = text.IndexOfAny(new[] { '<', '>', '=' });
            if (start < 0) return null;
            int end = start + (start + 1 < text.Length && text[start + 1] == '=' ? 2 : 1);
            return text.Substring(0, start).Trim() switch {
                "width" => Compare(media.Width, text.Substring(start, end - start), text.Substring(end).Trim()),
                "height" => Compare(media.Height, text.Substring(start, end - start), text.Substring(end).Trim()),
                _ => null
            };
        }

        static bool? Compare(double actual, string comparison, string value) {
            if (double.IsNaN(actual) || !TryTextPositionLength(value, double.NaN, 16D, out double length, out bool percentage) || percentage || double.IsNaN(length)) return null;
            return comparison switch {
                ">=" => actual >= length,
                "<=" => actual <= length,
                ">" => actual > length,
                "<" => actual < length,
                _ => Math.Abs(actual - length) < 0.000001D
            };
        }
    }

    /// <summary>Whether a current browser meets an <c>@supports</c> condition. Null means that this is not known here.</summary>
    private static bool? IsSvgSupportsConditionMet(string condition, SvgPaintServerRegistry paintServers) {
        return EvaluateSvgCssCondition(TrimSvgCssWhitespace(condition), 0, Declaration);

        bool? Declaration(string text) {
            int colon = text.IndexOf(':');
            if (colon <= 0) return null;
            string name = text.Substring(0, colon).Trim(), value = text.Substring(colon + 1).Trim();
            if (name.StartsWith("--", StringComparison.Ordinal)) return true;
            name = name.ToLowerInvariant();
            // These prefixes belong to one browser family, which is not the one that pictures are compared with.
            if (name.StartsWith("-moz-", StringComparison.Ordinal) || name.StartsWith("-ms-", StringComparison.Ordinal) || name.StartsWith("-o-", StringComparison.Ordinal)) return false;
            if (name == "display") {
                return value.ToLowerInvariant() is "none" or "inline" or "block" or "inline-block" or "flex" or "inline-flex" or "grid" or "inline-grid" or "table" or "inline-table" or
                    "table-row" or "table-cell" or "contents" or "flow-root" or "list-item" or "initial" or "inherit" or "unset" or "revert" or "revert-layer";
            }
            int ignored = 0;
            return IsSupportedSvgCssDeclaration(new SvgCssDeclaration(name, ResolveSvgLightDark(value), important: false), paintServers, ref ignored) ? true : null;
        }
    }

    /// <summary>Evaluates terms in brackets that are joined with "and" or "or" or negated with "not".</summary>
    private static bool? EvaluateSvgCssCondition(string text, int depth, Func<string, bool?> evaluate) {
        if (depth > MaximumSvgCssConditionDepth || text.Length > MaximumSvgCssConditionLength) return null;
        string rest = TrimSvgCssWhitespace(text);
        bool negated = TakeSvgCssKeyword(ref rest, "not");
        bool? result = Term();
        if (negated) return rest.Length == 0 ? SvgCssNot(result) : null;
        while (rest.Length > 0) {
            if (TakeSvgCssKeyword(ref rest, "and")) result = SvgCssAnd(result, Term());
            else if (TakeSvgCssKeyword(ref rest, "or")) result = SvgCssOr(result, Term());
            else return null;
        }
        return result;

        bool? Term() {
            int open = rest.IndexOf('(');
            int close = open < 0 ? -1 : FindSvgCssBlockEnd(rest, open + 1, '(', ')');
            if (close < 0) {
                rest = string.Empty;
                return null;
            }
            string function = rest.Substring(0, open).Trim(), inner = TrimSvgCssWhitespace(rest.Substring(open + 1, close - open - 1));
            rest = TrimSvgCssWhitespace(rest.Substring(close + 1));
            if (function.Length > 0) {
                return function.Equals("selector", StringComparison.OrdinalIgnoreCase) && (IsInteractiveSvgSelector(inner) || TryCalculateSvgSpecificity(inner, out _, out _)) ? true : null;
            }
            string start = inner;
            return inner.StartsWith("(", StringComparison.Ordinal) || inner.StartsWith("selector(", StringComparison.OrdinalIgnoreCase) || TakeSvgCssKeyword(ref start, "not")
                ? EvaluateSvgCssCondition(inner, depth + 1, evaluate) : evaluate(inner);
        }
    }

    private static bool TakeSvgCssKeyword(ref string text, string keyword) {
        if (!text.StartsWith(keyword, StringComparison.OrdinalIgnoreCase) || text.Length > keyword.Length && !IsSvgCssWhitespace(text[keyword.Length]) && text[keyword.Length] != '(') return false;
        text = TrimSvgCssWhitespace(text.Substring(keyword.Length));
        return true;
    }

    private static bool? SvgCssNot(bool? value) => !value;
    private static bool? SvgCssAnd(bool? left, bool? right) => left & right;
    private static bool? SvgCssOr(bool? left, bool? right) => left | right;

    /// <summary>Whether a block sets a property that changes the drawing, wherever its rules apply.</summary>
    private static bool ChangesSvgPresentation(string body) {
        foreach (string part in body.Split('{', '}', ';')) {
            int colon = part.IndexOf(':');
            if (colon > 0 && IsSvgPresentationPropertyName(TrimSvgCssWhitespace(part.Substring(0, colon)))) return true;
        }
        return false;
    }
}
