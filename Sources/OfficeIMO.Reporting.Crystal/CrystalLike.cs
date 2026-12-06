using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal static class CrystalLike {
    /// <summary>Matches a Crystal LIKE pattern with an implicit wildcard at either end.</summary>
    /// <remarks>Crystal LIKE ignores letter case, so characters compare by their invariant upper-case form.</remarks>
    internal static bool ContainsMatch(string value, string pattern, ReportScope scope, CancellationToken token) {
        int position = 0;
        int offset = 0;
        int restart = 0;
        int afterWildcard = 0;
        while (position < value.Length) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            if (offset == pattern.Length) return true;
            char current = pattern[offset];
            if (current == '*') {
                afterWildcard = ++offset;
                restart = position;
            } else if (current == '?' || char.ToUpperInvariant(current) == char.ToUpperInvariant(value[position])) {
                offset++;
                position++;
            } else {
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
