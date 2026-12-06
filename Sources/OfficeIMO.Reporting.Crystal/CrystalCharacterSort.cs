namespace OfficeIMO.Reporting.Crystal;

/// <summary>Implements Crystal's ordering categories for a declared single-character field.</summary>
internal static class CrystalCharacterSort {
    internal static readonly IComparer<string?> Comparer = Comparer<string?>.Create(Compare);

    private static int Compare(string? left, string? right) {
        if (string.IsNullOrEmpty(left) || string.IsNullOrEmpty(right)) return StringComparer.Ordinal.Compare(left, right);
        int group = Category(left![0]).CompareTo(Category(right![0]));
        return group == 0 ? StringComparer.Ordinal.Compare(left, right) : group;
    }

    private static int Category(char value) {
        if (char.IsWhiteSpace(value)) return 0;
        if (char.IsPunctuation(value) || char.IsSymbol(value)) return 1;
        if (char.IsDigit(value)) return 2;
        if (char.IsUpper(value)) return 3;
        if (char.IsLower(value)) return 4;
        return 5;
    }
}
