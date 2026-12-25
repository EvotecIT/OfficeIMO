namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    private static readonly string[] GridTemplateLonghands = { "grid-template-rows", "grid-template-columns", "grid-template-areas" };
    private static readonly string[] GridLonghands = GridTemplateLonghands.Concat(new[] { "grid-auto-rows", "grid-auto-columns", "grid-auto-flow" }).ToArray();

    /// <summary>Expands <c>grid-template</c> and <c>grid</c>, which also resets the automatic tracks.</summary>
    private static bool TryExpandGridTemplateShorthand(string propertyName, string value, out IReadOnlyList<KeyValuePair<string, string>> longhands) {
        string[] names = GetDeferredLayoutShorthandLonghands(propertyName)!;
        string trimmed = value.Trim();
        string[]? values = IsCssWideKeyword(trimmed) ? names.Select(_ => trimmed).ToArray()
            : ReadGridTemplate(trimmed) is { } template ? template.Concat(new[] { "auto", "auto", "row" }).ToArray()
            : propertyName == "grid" ? ReadGridAutoFlow(trimmed) : null;
        longhands = values == null ? Array.Empty<KeyValuePair<string, string>>()
            : names.Select((name, index) => new KeyValuePair<string, string>(name, values[index])).ToArray();
        return values != null;
    }

    /// <summary>The rows, columns and areas of a <c>grid-template</c> value, or null when it is not valid.</summary>
    private static string[]? ReadGridTemplate(string value) {
        if (string.Equals(value, "none", StringComparison.OrdinalIgnoreCase)) return new[] { "none", "none", "none" };
        IReadOnlyList<string> parts = HtmlRenderCssValues.SplitTopLevel(value, '/');
        if (parts.Count is < 1 or > 2) return null;
        string columns = parts.Count == 2 ? parts[1].Trim() : "none";
        if (!IsGridTemplateSyntax("grid-template-columns", columns)) return null;
        string rows = parts[0].Trim();
        string areas = "none";
        if (rows.IndexOf('"') >= 0 || rows.IndexOf('\'') >= 0) {
            if (!TryReadGridAreaRows(rows, out rows, out areas) || !IsGridTemplateSyntax("grid-template-areas", areas)) return null;
        } else if (parts.Count != 2) {
            return null;
        }
        return IsGridTemplateSyntax("grid-template-rows", rows) ? new[] { rows, columns, areas } : null;
    }

    /// <summary>Reads rows such as <c>[top] "a b" 40px [middle] "c d"</c>. A row without a size is automatic.</summary>
    private static bool TryReadGridAreaRows(string value, out string rows, out string areas) {
        var tracks = new List<string>();
        var names = new List<string>();
        var strings = new List<string>();
        bool needsSize = false;
        rows = areas = string.Empty;
        foreach (string token in SplitGridAreaTokens(value)) {
            if (token[0] is '"' or '\'') {
                EndRow();
                AddLineNames();
                strings.Add(token);
                needsSize = true;
            } else if (token[0] == '[') {
                EndRow();
                names.Add(token.Substring(1, token.Length - 2).Trim());
            } else {
                if (!needsSize) return false;
                tracks.Add(token);
                needsSize = false;
            }
        }
        EndRow();
        AddLineNames();
        rows = string.Join(" ", tracks);
        areas = string.Join(" ", strings);
        return strings.Count > 0;

        void EndRow() {
            if (needsSize) tracks.Add("auto");
            needsSize = false;
        }

        // Names after one row and before the next belong to the same line.
        void AddLineNames() {
            if (names.Count > 0) tracks.Add("[" + string.Join(" ", names) + "]");
            names.Clear();
        }
    }

    // Minified styles leave out the spaces around strings and line names.
    private static IEnumerable<string> SplitGridAreaTokens(string value) {
        int start = 0;
        while (start < value.Length) {
            if (char.IsWhiteSpace(value[start])) {
                start++;
                continue;
            }
            int end = start + 1;
            if (value[start] is '"' or '\'' or '[') {
                char close = value[start] == '[' ? ']' : value[start];
                while (end < value.Length && value[end] != close) end++;
                end = Math.Min(value.Length, end + 1);
                if (end - start < 2 || value[end - 1] != close) close = '\0';
                yield return close == '\0' ? "invalid" : value.Substring(start, end - start);
            } else {
                int depth = value[start] == '(' ? 1 : 0;
                while (end < value.Length && (depth > 0 || !char.IsWhiteSpace(value[end]) && value[end] is not ('"' or '\'' or '['))) {
                    depth += value[end] == '(' ? 1 : value[end] == ')' ? -1 : 0;
                    end++;
                }
                yield return value.Substring(start, end - start);
            }
            start = end;
        }
    }

    /// <summary>Reads the forms of <c>grid</c> with <c>auto-flow</c>, in the order of its longhands.</summary>
    private static string[]? ReadGridAutoFlow(string value) {
        IReadOnlyList<string> parts = HtmlRenderCssValues.SplitTopLevel(value, '/');
        if (parts.Count != 2) return null;
        if (TryReadAutoFlow(parts[0], out string rowSizes, out string dense)) {
            string columns = parts[1].Trim();
            return IsGridTemplateSyntax("grid-template-columns", columns)
                ? new[] { "none", columns, "none", rowSizes, "auto", "row" + dense } : null;
        }
        string rows = parts[0].Trim();
        return TryReadAutoFlow(parts[1], out string columnSizes, out dense) && IsGridTemplateSyntax("grid-template-rows", rows)
            ? new[] { rows, "none", "none", "auto", columnSizes, "column" + dense } : null;

        static bool TryReadAutoFlow(string part, out string sizes, out string dense) {
            IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(part);
            // The two keywords come first, in any order.
            string[] keywords = tokens.Take(2).Select(token => token.ToLowerInvariant()).TakeWhile(token => token is "auto-flow" or "dense").Distinct().ToArray();
            dense = keywords.Contains("dense") ? " dense" : string.Empty;
            sizes = tokens.Count == keywords.Length ? "auto" : string.Join(" ", tokens.Skip(keywords.Length));
            return keywords.Contains("auto-flow") && IsGridAutoTrackSyntax(sizes);
        }
    }

    private static bool IsGridAutoFlowSyntax(string value) {
        string normalized = string.Join(" ", HtmlRenderCssValues.SplitWhitespace(value.ToLowerInvariant()));
        return HtmlCssCustomPropertyResolver.ContainsVarFunction(value) || IsCssWideKeyword(normalized)
            || IsKnownKeyword(normalized, "row", "column", "dense", "row dense", "dense row", "column dense", "dense column");
    }

    private static bool IsInsetSyntax(string value) {
        IReadOnlyList<string> sides = HtmlRenderCssValues.SplitWhitespace(value);
        return sides.Count is >= 1 and <= 4 && sides.All(IsInsetSideSyntax);
    }

    private static bool IsInsetSideSyntax(string value) {
        string trimmed = value.Trim();
        return string.Equals(trimmed, "auto", StringComparison.OrdinalIgnoreCase)
            || HtmlRenderCssValues.HasExplicitLengthSyntax(trimmed, allowPercentage: true, allowUnitlessZero: true)
            && TryValidateCssLength(trimmed, out _);
    }

    // Automatic tracks take the sizes of a template, but no line names, repetition or keywords for the whole list.
    private static bool IsGridAutoTrackSyntax(string value) =>
        value.IndexOf('[') < 0 && value.IndexOf("repeat(", StringComparison.OrdinalIgnoreCase) < 0
        && !IsKnownKeyword(value.Trim().ToLowerInvariant(), "none") && !value.TrimStart().StartsWith("subgrid", StringComparison.OrdinalIgnoreCase)
        && IsGridTemplateSyntax("grid-template-rows", value);
}
