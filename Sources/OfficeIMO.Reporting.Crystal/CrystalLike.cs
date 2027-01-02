using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal static class CrystalLike {
    /// <summary>Matches a Crystal LIKE pattern, ignoring case with invariant character comparisons.</summary>
    internal static bool Matches(string value, string pattern, ReportScope scope, CancellationToken token) {
        int position = 0;
        int offset = 0;
        int restart = 0;
        int afterWildcard = -1;
        while (position < value.Length) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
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
