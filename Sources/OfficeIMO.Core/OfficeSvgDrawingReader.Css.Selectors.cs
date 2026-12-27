using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static void SetSvgCssWinner(
        IDictionary<string, SvgCssWinner> winners,
        SvgCssDeclaration declaration,
        SvgCssSpecificity specificity,
        int order) {
        if (winners.TryGetValue(declaration.Name, out SvgCssWinner existing)) {
            if (existing.Important != declaration.Important && !declaration.Important) return;
            int specificityOrder = specificity.CompareTo(existing.Specificity);
            if (existing.Important == declaration.Important
                && (specificityOrder < 0 || specificityOrder == 0 && order < existing.Order)) return;
        }
        winners[declaration.Name] = new SvgCssWinner(declaration.Value, declaration.Important, specificity, order);
    }

    private static bool MatchesSvgSelector(
        XElement element,
        IReadOnlyList<SvgSelectorPart> parts,
        XNamespace svgNamespace,
        ref long remainingWork,
        ref bool workExceeded) {
        if (parts.Count == 0) return false;
        XElement? current = element;
        int index = parts.Count - 1;
        if (!TryConsumeSvgCssMatchWork(ref remainingWork, ref workExceeded)) return false;
        if (!MatchesSvgCompound(current, parts[index].Compound, svgNamespace)) return false;
        while (index > 0) {
            bool directParent = parts[index].DirectParent;
            index--;
            if (directParent) {
                current = current.Parent;
                if (!TryConsumeSvgCssMatchWork(ref remainingWork, ref workExceeded)) return false;
                if (current == null || !MatchesSvgCompound(current, parts[index].Compound, svgNamespace)) return false;
            } else {
                current = current.Parent;
                while (current != null) {
                    if (!TryConsumeSvgCssMatchWork(ref remainingWork, ref workExceeded)) return false;
                    if (MatchesSvgCompound(current, parts[index].Compound, svgNamespace)) break;
                    current = current.Parent;
                }
                if (current == null) return false;
            }
        }
        return true;
    }

    private static bool TryParseSvgSelector(string selector, out IReadOnlyList<SvgSelectorPart> parsed) {
        var parts = new List<SvgSelectorPart>();
        int cursor = 0;
        bool directParent = false;
        while (cursor < selector.Length && IsSvgCssWhitespace(selector[cursor])) cursor++;
        if (cursor >= selector.Length || selector[cursor] == '>') {
            parsed = Array.Empty<SvgSelectorPart>();
            return false;
        }
        while (cursor < selector.Length) {
            int start = cursor;
            int brackets = 0;
            char quote = '\0';
            while (cursor < selector.Length) {
                char current = selector[cursor];
                if (quote != '\0') {
                    if (current == quote && !IsEscapedSvgCssCharacter(selector, cursor)) quote = '\0';
                } else if (current is '\'' or '"') quote = current;
                else if (current == '[') brackets++;
                else if (current == ']') {
                    if (--brackets < 0) {
                        parsed = Array.Empty<SvgSelectorPart>();
                        return false;
                    }
                } else if (brackets == 0 && (current == '>' || IsSvgCssWhitespace(current))) break;
                cursor++;
            }
            if (quote != '\0' || brackets != 0 || cursor == start) {
                parsed = Array.Empty<SvgSelectorPart>();
                return false;
            }
            parts.Add(new SvgSelectorPart(selector.Substring(start, cursor - start), directParent));
            bool hadWhitespace = false;
            while (cursor < selector.Length && IsSvgCssWhitespace(selector[cursor])) {
                hadWhitespace = true;
                cursor++;
            }
            if (cursor >= selector.Length) break;
            if (selector[cursor] == '>') {
                directParent = true;
                cursor++;
                while (cursor < selector.Length && IsSvgCssWhitespace(selector[cursor])) cursor++;
                if (cursor >= selector.Length || selector[cursor] == '>') {
                    parsed = Array.Empty<SvgSelectorPart>();
                    return false;
                }
            } else if (hadWhitespace) {
                directParent = false;
            } else {
                parsed = Array.Empty<SvgSelectorPart>();
                return false;
            }
        }
        parsed = parts.AsReadOnly();
        return parts.Count > 0;
    }

    private static bool MatchesSvgCompound(XElement element, string compound, XNamespace svgNamespace) {
        if (!IsNativeSvgElement(element, svgNamespace) && element.Name.NamespaceName != SvgHtmlNamespace) return false;
        if (compound.Length == 0) return false;
        int index = 0;
        if (!IsSvgSelectorMarker(compound[0])) {
            int start = index;
            while (index < compound.Length && !IsSvgSelectorMarker(compound[index])) index++;
            string type = compound.Substring(start, index - start);
            if (type != "*" && !element.Name.LocalName.Equals(type, StringComparison.Ordinal)) return false;
        }
        while (index < compound.Length) {
            char marker = compound[index++];
            if (marker == '#') {
                string id = ReadSvgSelectorName(compound, ref index);
                if (!string.Equals(element.Attribute("id")?.Value, id, StringComparison.Ordinal)) return false;
            } else if (marker == '.') {
                string className = ReadSvgSelectorName(compound, ref index);
                string[] classes = (element.Attribute("class")?.Value ?? string.Empty).Split(
                    new[] { ' ', '\t', '\n', '\r', '\f' },
                    StringSplitOptions.RemoveEmptyEntries);
                if (!classes.Contains(className, StringComparer.Ordinal)) return false;
            } else if (marker == ':') {
                string state = ReadSvgSelectorName(compound, ref index);
                if (state == "root" ? element.Parent != null : state != "first-child" || element.Parent != null && element.Parent.Elements().First() != element) return false;
            } else if (marker == '[') {
                int close = compound.IndexOf(']', index);
                if (close < 0) return false;
                string predicate = TrimSvgCssWhitespace(compound.Substring(index, close - index));
                int equals = predicate.IndexOf('=');
                string name = TrimSvgCssWhitespace(equals < 0 ? predicate : predicate.Substring(0, equals));
                XAttribute? attribute = element.Attributes().FirstOrDefault(item =>
                    item.Name.NamespaceName.Length == 0 && item.Name.LocalName.Equals(name, StringComparison.Ordinal));
                if (attribute == null) return false;
                if (equals >= 0) {
                    string expected = TrimSvgCssWhitespace(predicate.Substring(equals + 1));
                    if (expected[0] is '\'' or '"') expected = expected.Substring(1, expected.Length - 2);
                    if (!string.Equals(attribute.Value, expected, StringComparison.Ordinal)) return false;
                }
                index = close + 1;
            } else return false;
        }
        return true;
    }

    private static bool IsSvgSelectorMarker(char character) => character is '#' or '.' or '[' or ':';

    /// <summary>Whether a selector only matches while somebody uses the page, as <c>:hover</c> does.</summary>
    private static bool IsInteractiveSvgSelector(string selector) {
        char quote = '\0';
        int depth = 0;
        for (int index = 0; index < selector.Length; index++) {
            char character = selector[index];
            if (quote != '\0') {
                if (character == quote) quote = '\0';
            } else if (character is '\'' or '"') {
                quote = character;
            } else if (character is '[' or '(') {
                depth++;
            } else if (character is ']' or ')') {
                depth--;
            } else if (character == ':' && depth == 0) {
                // Inside parentheses, as in :not(:hover), the rest can still match.
                foreach (string state in new[] { "hover", "active", "focus", "visited", "target" }) {
                    if (string.Compare(selector, index + 1, state, 0, state.Length, StringComparison.OrdinalIgnoreCase) == 0) return true;
                }
            }
        }
        return false;
    }

    private static string ReadSvgSelectorName(string text, ref int index) {
        int start = index;
        while (index < text.Length && !IsSvgSelectorMarker(text[index])) index++;
        return text.Substring(start, index - start);
    }

    private static bool TryCalculateSvgSpecificity(
        string selector,
        out SvgCssSpecificity specificity,
        out IReadOnlyList<SvgSelectorPart> parts) {
        specificity = default;
        parts = Array.Empty<SvgSelectorPart>();
        if (selector.Length > MaximumSvgCssSelectorLength) return false;
        if (selector.IndexOf('+') >= 0 || selector.IndexOf('~') >= 0 ||
            selector.IndexOf('|') >= 0 || selector.IndexOf('\\') >= 0 ||
            selector.IndexOf('(') >= 0 || selector.IndexOf(')') >= 0 ||
            selector.IndexOf("^=", StringComparison.Ordinal) >= 0 || selector.IndexOf("$=", StringComparison.Ordinal) >= 0 ||
            selector.IndexOf("*=", StringComparison.Ordinal) >= 0 || selector.IndexOf("|=", StringComparison.Ordinal) >= 0 ||
            selector.IndexOf("~=", StringComparison.Ordinal) >= 0) return false;
        if (!TryParseSvgSelector(selector, out parts)) return false;
        int ids = 0;
        int classes = 0;
        int types = 0;
        foreach (SvgSelectorPart part in parts) {
            string compound = part.Compound;
            if (!HasSupportedSvgCompoundSelectorSyntax(compound)) return false;
            int cursor = 0;
            if (!IsSvgSelectorMarker(compound[cursor])) {
                while (cursor < compound.Length && !IsSvgSelectorMarker(compound[cursor])) cursor++;
                if (compound[0] != '*') types++;
            }
            while (cursor < compound.Length) {
                char marker = compound[cursor++];
                if (marker == '#') {
                    ids++;
                    while (cursor < compound.Length && !IsSvgSelectorMarker(compound[cursor])) cursor++;
                } else if (marker is '.' or ':') {
                    classes++;
                    while (cursor < compound.Length && !IsSvgSelectorMarker(compound[cursor])) cursor++;
                } else if (marker == '[') {
                    classes++;
                    int close = compound.IndexOf(']', cursor);
                    if (close < 0) return false;
                    cursor = close + 1;
                } else {
                    return false;
                }
            }
        }
        specificity = new SvgCssSpecificity(0, ids, classes, types);
        return true;
    }

    private static bool TryConsumeSvgCssMatchWork(ref long remainingWork, ref bool exceeded) {
        if (remainingWork-- > 0L) return true;
        exceeded = true;
        return false;
    }

    private static bool HasSupportedSvgCompoundSelectorSyntax(string compound) {
        if (compound.Length == 0) return false;
        int cursor = 0;
        if (!IsSvgSelectorMarker(compound[cursor])) {
            int nameStart = cursor;
            while (cursor < compound.Length && !IsSvgSelectorMarker(compound[cursor])) cursor++;
            string typeName = compound.Substring(nameStart, cursor - nameStart);
            if (typeName != "*" && !IsSupportedSvgSelectorIdentifier(typeName)) return false;
        }
        while (cursor < compound.Length) {
            char marker = compound[cursor++];
            if (marker is '#' or '.') {
                int nameStart = cursor;
                while (cursor < compound.Length && !IsSvgSelectorMarker(compound[cursor])) cursor++;
                if (!IsSupportedSvgSelectorIdentifier(compound.Substring(nameStart, cursor - nameStart))) return false;
                continue;
            }
            if (marker == ':') {
                if (ReadSvgSelectorName(compound, ref cursor) is not ("root" or "first-child")) return false;
                continue;
            }
            if (marker != '[') return false;
            int close = compound.IndexOf(']', cursor);
            if (close < 0) return false;
            string predicate = TrimSvgCssWhitespace(compound.Substring(cursor, close - cursor));
            if (predicate.Length == 0 || predicate.IndexOf('[') >= 0) return false;
            int equals = predicate.IndexOf('=');
            string name = TrimSvgCssWhitespace(equals < 0 ? predicate : predicate.Substring(0, equals));
            if (!IsSupportedSvgSelectorIdentifier(name)) return false;
            if (equals >= 0) {
                if (predicate.IndexOf('=', equals + 1) >= 0) return false;
                string expected = TrimSvgCssWhitespace(predicate.Substring(equals + 1));
                if (expected.Length == 0) return false;
                if (expected[0] is '\'' or '"') {
                    if (expected.Length < 2 || expected[expected.Length - 1] != expected[0]) return false;
                    string quoted = expected.Substring(1, expected.Length - 2);
                    if (quoted.IndexOf(expected[0]) >= 0 || quoted.IndexOf('\\') >= 0 || quoted.Any(char.IsControl)) return false;
                } else if (!IsSupportedSvgSelectorIdentifier(expected)) return false;
            }
            cursor = close + 1;
        }
        return true;
    }

    private static bool IsSupportedSvgSelectorIdentifier(string name) {
        if (name.Length == 0 || name[0] == '-' || char.IsDigit(name[0])) return false;
        foreach (char character in name) {
            if (!char.IsLetterOrDigit(character) && character != '-' && character != '_') return false;
        }
        return true;
    }

    private static bool IsSvgCssWhitespace(char character) =>
        character is ' ' or '\t' or '\n' or '\r' or '\f';

    private static string TrimSvgCssWhitespace(string value) {
        int start = 0;
        while (start < value.Length && IsSvgCssWhitespace(value[start])) start++;
        int end = value.Length;
        while (end > start && IsSvgCssWhitespace(value[end - 1])) end--;
        return value.Substring(start, end - start);
    }
}
