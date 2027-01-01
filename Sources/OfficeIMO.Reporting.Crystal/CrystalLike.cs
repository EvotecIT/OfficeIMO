using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal static class CrystalLike {
    /// <summary>Matches a Crystal LIKE pattern with an implicit wildcard at either end.</summary>
    /// <remarks>Crystal LIKE ignores letter case, so characters compare by their invariant upper-case form.</remarks>
    internal static bool ContainsMatch(string value, string pattern, ReportScope scope, CancellationToken token) =>
        Matches(value, pattern, scope, token, contains: true);

    internal static bool Matches(string value, string pattern, ReportScope scope, CancellationToken token, bool contains = false) {
        int position = 0;
        int offset = 0;
        int restart = 0;
        int afterWildcard = contains ? 0 : -1;
        while (position < value.Length) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            if (offset == pattern.Length && contains) return true;
            if (offset < pattern.Length && pattern[offset] == '*') {
                afterWildcard = ++offset;
                restart = position;
            } else if (offset < pattern.Length &&
                (pattern[offset] == '?' || char.ToUpperInvariant(pattern[offset]) == char.ToUpperInvariant(value[position]))) {
                offset++;
                position++;
            } else {
                if (afterWildcard < 0) return false;
                position = ++restart;
                offset = afterWildcard;
            }
        }
        while (offset < pattern.Length && pattern[offset] == '*') {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            offset++;
        }
        return offset == pattern.Length;
    }
}
