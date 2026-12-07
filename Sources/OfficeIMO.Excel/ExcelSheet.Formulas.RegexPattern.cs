using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private sealed class FormulaRegexPattern {
            internal readonly Regex Regex;
            internal readonly int[] Groups;

            internal FormulaRegexPattern(Regex regex, int[] groups) {
                Regex = regex;
                Groups = groups;
            }

            internal bool TryGetGroup(string name, out int group) {
                if (int.TryParse(name, NumberStyles.None, CultureInfo.InvariantCulture, out int index)) {
                    group = index >= 0 && index < Groups.Length ? Groups[index] : -1;
                } else {
                    group = Regex.GroupNumberFromName(name);
                }
                return group >= 0;
            }
        }

        private static bool TryCompileFormulaRegex(string pattern, bool ignoreCase, out FormulaRegexPattern? compiled) {
            compiled = null;
            if (pattern.Length > CoerceValueHelper.SharedStringCharacterLimit) return false;
            if (pattern.StartsWith("(*UCP)", StringComparison.Ordinal)) pattern = pattern.Substring(6);
            var groups = new List<string?> { null };
            var names = new HashSet<string>(StringComparer.Ordinal);
            List<(int Start, int Length, int Group)>? backreferences = null;
            var captureScopes = new Stack<bool>();
            bool explicitCapture = false;
            bool rewriteExplicitReferences = false;
            bool inClass = false;
            for (int i = 0; i < pattern.Length; i++) {
                char current = pattern[i];
                if (current == '\\' && i + 1 < pattern.Length) {
                    char escaped = pattern[++i];
                    if (escaped is 'K' or 'X' or 'R' or 'C' or 'Q') return false;
                    if (escaped == 'g') {
                        if (inClass || i + 2 >= pattern.Length || pattern[i + 1] != '{') return false;
                        int end = pattern.IndexOf('}', i + 2);
                        if (end < 0 || !int.TryParse(pattern.Substring(i + 2, end - i - 2), NumberStyles.None,
                            CultureInfo.InvariantCulture, out int explicitGroup) || explicitGroup == 0) return false;
                        (backreferences ??= new List<(int, int, int)>()).Add((i - 1, end - i + 2, explicitGroup));
                        rewriteExplicitReferences = true;
                        i = end;
                        continue;
                    }
                    if (!inClass && escaped is >= '1' and <= '9') {
                        int end = i + 1;
                        while (end < pattern.Length && pattern[end] is >= '0' and <= '9') end++;
                        if (int.TryParse(pattern.Substring(i, end - i), NumberStyles.None, CultureInfo.InvariantCulture, out int group)
                            && (group < 10 || group < groups.Count)) {
                            (backreferences ??= new List<(int, int, int)>()).Add((i - 1, end - i + 1, group));
                        }
                    }
                    if ((escaped is 'p' or 'P') && i + 1 < pattern.Length && pattern[i + 1] == '{') {
                        int closingProperty = pattern.IndexOf('}', i + 2);
                        if (closingProperty >= 0) i = closingProperty;
                    }
                    continue;
                }
                if (current == '[' && !inClass) {
                    inClass = true;
                    if (i + 1 < pattern.Length && pattern[i + 1] == '^') i++;
                    // A closing bracket in the first position is a literal character in the class.
                    if (i + 1 < pattern.Length && pattern[i + 1] == ']') i++;
                    continue;
                }
                if (current == ']') { inClass = false; continue; }
                if (inClass) continue;
                if (current == ')' && captureScopes.Count > 0) explicitCapture = captureScopes.Pop();
                if ((current is '*' or '+' or '?' or '}') && i + 1 < pattern.Length && pattern[i + 1] == '+') return false;
                if (current != '(') continue;
                if (i + 1 < pattern.Length && pattern[i + 1] == '*') return false;
                if (i + 1 >= pattern.Length || pattern[i + 1] != '?') {
                    captureScopes.Push(explicitCapture);
                    if (!explicitCapture) groups.Add(null);
                    continue;
                }
                if (i + 2 >= pattern.Length) continue;
                if (TryReadRegexCaptureOption(pattern, i + 2, explicitCapture, out int optionEnd, out bool newCapture)) {
                    if (pattern[optionEnd] == ':') captureScopes.Push(explicitCapture);
                    explicitCapture = newCapture;
                    i = optionEnd;
                    continue;
                }
                captureScopes.Push(explicitCapture);
                char kind = pattern[i + 2];
                if (kind is '|' or 'P' or 'J' or 'R' or 'C' or '#' or '(' || char.IsDigit(kind)) return false;
                if (kind != '<' && kind != '\'') continue;
                if (kind == '<' && i + 3 < pattern.Length && pattern[i + 3] is '=' or '!') continue;
                int close = pattern.IndexOf(kind == '<' ? '>' : '\'', i + 3);
                if (close < 0) continue;
                string name = pattern.Substring(i + 3, close - i - 3);
                if (name.Length == 0 || char.IsDigit(name[0]) || name.IndexOf('-') >= 0 || !names.Add(name)) return true;
                groups.Add(name);
                i = close;
            }

            if (backreferences != null && (rewriteExplicitReferences || names.Count > 0 && names.Count < groups.Count - 1)) {
                pattern = RewriteRegexBackreferences(pattern, groups, backreferences);
            }
            try {
                var regex = new Regex(pattern, RegexOptions.CultureInvariant | (ignoreCase ? RegexOptions.IgnoreCase : RegexOptions.None),
                    TimeSpan.FromMilliseconds(50));
                if (regex.GetGroupNumbers().Length != groups.Count) return false;
                var ordered = new int[groups.Count];
                int unnamedCount = 0;
                for (int i = 1; i < ordered.Length; i++) {
                    ordered[i] = groups[i] is string name ? regex.GroupNumberFromName(name) : ++unnamedCount;
                    if (ordered[i] < 0) return false;
                }
                compiled = new FormulaRegexPattern(regex, ordered);
                return true;
            } catch (ArgumentException) {
                return true;
            }
        }

        private static bool TryReadRegexCaptureOption(string pattern, int start, bool explicitCapture,
            out int end, out bool newCapture) {
            newCapture = explicitCapture;
            bool enabled = true;
            end = start;
            for (; end < pattern.Length; end++) {
                char option = pattern[end];
                switch (option) {
                    case 'n': newCapture = enabled; break;
                    case '-': enabled = false; break;
                    case 'i': case 'm': case 's': case 'x': break;
                    case ':': case ')': return end > start;
                    default: return false;
                }
            }
            return false;
        }

        // Excel numbers captures in pattern order. .NET numbers unnamed captures before named captures.
        private static string RewriteRegexBackreferences(string pattern, List<string?> groups,
            List<(int Start, int Length, int Group)> backreferences) {
            var unnamedOrdinals = new int[groups.Count];
            int unnamedCount = 0;
            for (int i = 1; i < groups.Count; i++) {
                if (groups[i] == null) unnamedOrdinals[i] = ++unnamedCount;
            }

            var rewritten = new StringBuilder(pattern.Length);
            int start = 0;
            foreach (var reference in backreferences) {
                if (reference.Group >= groups.Count) continue;
                string target = groups[reference.Group] ?? unnamedOrdinals[reference.Group].ToString(CultureInfo.InvariantCulture);
                rewritten.Append(pattern, start, reference.Start - start).Append("\\k<").Append(target).Append('>');
                start = reference.Start + reference.Length;
            }
            return rewritten.Append(pattern, start, pattern.Length - start).ToString();
        }

        private static bool TryReadRegexReplacement(string text, FormulaRegexPattern pattern, out List<(string? Literal, int Group)> parts) {
            var literal = new StringBuilder();
            parts = new List<(string?, int)>();
            for (int i = 0; i < text.Length; i++) {
                char current = text[i];
                if (current != '$' && current != '\\') { literal.Append(current); continue; }
                if (i + 1 == text.Length) return false;
                char next = text[++i];
                if (next == '$' || current == '\\' && next == '\\') { literal.Append(next); continue; }
                if (current == '\\' && next == 'g' && i + 1 < text.Length && text[i + 1] == '<') next = text[++i];
                int first = i;
                int end;
                if (next is '{' or '<') {
                    first++;
                    end = text.IndexOf(next == '{' ? '}' : '>', first);
                    if (end < 0) return false;
                    i = end;
                } else {
                    bool digits = next >= '0' && next <= '9';
                    if (!digits && !(current == '$' && (char.IsLetter(next) || next == '_'))) return false;
                    end = i + 1;
                    while (end < text.Length && (digits ? text[end] >= '0' && text[end] <= '9'
                        : char.IsLetterOrDigit(text[end]) || text[end] == '_')) end++;
                    i = end - 1;
                }
                if (!pattern.TryGetGroup(text.Substring(first, end - first), out int group)) return false;
                if (literal.Length > 0) { parts.Add((literal.ToString(), 0)); literal.Clear(); }
                parts.Add((null, group));
            }
            if (literal.Length > 0) parts.Add((literal.ToString(), 0));
            return true;
        }
    }
}
