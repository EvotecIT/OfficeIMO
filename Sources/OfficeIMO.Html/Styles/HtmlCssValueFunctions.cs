using System.Globalization;
using OfficeIMO.Html.Css;

namespace OfficeIMO.Html;

/// <summary>Reduces CSS functions whose result does not depend on layout before a value reaches its property parser.</summary>
internal static class HtmlCssValueFunctions {
    private const string LightDark = "light-dark(";
    private const int MaximumLightDarkFunctions = 64;

    internal static bool ContainsLightDark(string value) => FindLightDark(value) >= 0;

    /// <summary>Finds the next <c>light-dark()</c> that is not part of a quoted string or an address.</summary>
    private static int FindLightDark(string value) {
        if (value.Length < LightDark.Length || value.IndexOf(LightDark, StringComparison.OrdinalIgnoreCase) < 0) return -1;
        char quote = '\0';
        for (int index = 0; index < value.Length; index++) {
            char current = value[index];
            if (quote != '\0') {
                if (current == '\\') index++;
                else if (current == quote) quote = '\0';
                continue;
            }
            if (current is '"' or '\'') quote = current;
            if (current != '(') continue;
            string name = FunctionName(value, index, out int start);
            if (name.Equals("light-dark", StringComparison.OrdinalIgnoreCase)) return start;
            if (!name.Equals("url", StringComparison.OrdinalIgnoreCase)) continue;
            index = HtmlRenderCssValues.FindMatchingParenthesis(value, index);
            if (index < 0) return -1;
        }
        return -1;
    }

    /// <summary>Whether the used color scheme is dark. Light wins when a document supports both, as on paper.</summary>
    internal static bool IsDarkScheme(string? colorScheme) {
        if (string.IsNullOrWhiteSpace(colorScheme)) return false;
        IReadOnlyList<string> schemes = HtmlRenderCssValues.SplitWhitespace(colorScheme!.ToLowerInvariant());
        return schemes.Contains("dark") && !schemes.Contains("light");
    }

    /// <summary>Replaces each <c>light-dark()</c> with the color of the used scheme.</summary>
    internal static bool TryResolveLightDark(string value, bool dark, out string resolved) {
        resolved = value;
        for (int count = 0; ; count++) {
            int start = FindLightDark(resolved);
            if (start < 0) return true;
            int open = start + LightDark.Length - 1;
            int close = count == MaximumLightDarkFunctions ? -1 : HtmlRenderCssValues.FindMatchingParenthesis(resolved, open);
            if (close < 0) return false;
            IReadOnlyList<string> colors = HtmlRenderCssValues.SplitTopLevelCommas(resolved.Substring(open + 1, close - open - 1));
            if (colors.Count != 2) return false;
            resolved = resolved.Substring(0, start) + colors[dark ? 1 : 0].Trim() + resolved.Substring(close + 1);
        }
    }

    /// <summary>Whether a value uses a math function that needs the owned parser rather than the CSS provider.</summary>
    internal static bool ContainsManagedMath(string value) {
        for (int open = value.IndexOf('('); open >= 0; open = value.IndexOf('(', open + 1)) {
            if (HtmlCssMathParser.IsMathFunction(FunctionName(value, open, out _))) return true;
        }
        return false;
    }

    /// <summary>Whether every function in the value is one whose grammar is fully known, so a value that does not parse is invalid CSS.</summary>
    internal static bool UsesOnlySizeFunctions(string value) {
        for (int open = value.IndexOf('('); open >= 0; open = value.IndexOf('(', open + 1)) {
            string name = FunctionName(value, open, out _);
            if (name.Length > 0 && !HtmlCssMathParser.IsMathFunction(name) && !name.Equals("fit-content", StringComparison.OrdinalIgnoreCase)) return false;
        }
        return true;
    }

    /// <summary>
    /// Writes math functions that result in a number or an angle as literals, so that every property accepts them.
    /// Lengths and percentages keep their expression for the layout that knows their context.
    /// </summary>
    internal static string FoldNumericMath(string value) {
        if (value.IndexOf('(') < 0) return value;
        System.Text.StringBuilder? result = null;
        int copied = 0;
        char quote = '\0';
        for (int index = 0; index < value.Length; index++) {
            char current = value[index];
            if (quote != '\0') {
                if (current == '\\') index++;
                else if (current == quote) quote = '\0';
                continue;
            }
            if (current is '"' or '\'') quote = current;
            if (current != '(') continue;
            string name = FunctionName(value, index, out int start);
            if (name.Equals("url", StringComparison.OrdinalIgnoreCase)) {
                int end = HtmlRenderCssValues.FindMatchingParenthesis(value, index);
                if (end < 0) break;
                index = end;
                continue;
            }
            if (!HtmlCssMathParser.IsMathFunction(name)) continue;
            int close = HtmlRenderCssValues.FindMatchingParenthesis(value, index);
            if (close < 0) break;
            if (HtmlCssMathParser.TryParseMathFunction(value.Substring(start, close - start + 1), out HtmlCssMathExpression? expression)
                && HtmlCssMathResolver.TryResolveNumber(expression!, out double number)) {
                (result ??= new System.Text.StringBuilder(value.Length)).Append(value, copied, start - copied)
                    .Append(Format(expression!.IsAngle ? number * 180D / Math.PI : number)).Append(expression.IsAngle ? "deg" : string.Empty);
                copied = close + 1;
            }
            index = close;
        }
        return result == null ? value : result.Append(value, copied, value.Length - copied).ToString();
    }

    private static string Format(double value) {
        // An infinite calculation becomes the largest number that every property can still compute with.
        double bounded = Math.Max(-1E9D, Math.Min(1E9D, value));
        return OfficeIMO.Core.Internal.OfficeRoundTripText.Format(Math.Round(bounded, 12), CultureInfo.InvariantCulture);
    }

    private static string FunctionName(string value, int open, out int start) {
        start = open;
        while (start > 0 && (char.IsLetterOrDigit(value[start - 1]) || value[start - 1] is '-' or '_')) start--;
        return value.Substring(start, open - start);
    }
}
