namespace OfficeIMO.Reporting;

internal sealed record ReportParameterRange(object? Lower, object? Upper, bool IncludeLower, bool IncludeUpper) {
    internal bool Contains(object value) =>
        (Lower is null || Compare(value, Lower) >= (IncludeLower ? 0 : 1)) &&
        (Upper is null || Compare(value, Upper) <= (IncludeUpper ? 0 : -1));

    internal static int Compare(object left, object right) =>
        left is string text ? string.CompareOrdinal(text, (string)right) : ((IComparable)left).CompareTo(right);
}
