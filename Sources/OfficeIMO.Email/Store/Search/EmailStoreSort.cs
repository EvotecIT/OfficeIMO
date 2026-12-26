namespace OfficeIMO.Email.Store;

/// <summary>One ordering clause of an <see cref="EmailStoreQuery"/>.</summary>
public sealed class EmailStoreSort {
    /// <summary>Creates an ordering clause.</summary>
    /// <param name="field">Field to order by.</param>
    /// <param name="descending">Whether the highest values come first.</param>
    /// <param name="nullsFirst">Whether items without a value come first, in either direction.</param>
    public EmailStoreSort(EmailStoreField field, bool descending = false, bool nullsFirst = false) {
        Field = field ?? throw new ArgumentNullException(nameof(field));
        Descending = descending;
        NullsFirst = nullsFirst;
    }

    /// <summary>Field being ordered.</summary>
    public EmailStoreField Field { get; }

    /// <summary>Whether the highest values come first.</summary>
    public bool Descending { get; }

    /// <summary>Whether items without a value come first, in either direction.</summary>
    public bool NullsFirst { get; }

    internal int Compare(EmailStoreQueryRow left, EmailStoreQueryRow right) =>
        CompareValues(Field.Read(left), Field.Read(right));

    internal int CompareValues(object? left, object? right) {
        if (left == null || right == null) {
            if (left == null && right == null) return 0;
            return (left == null) == NullsFirst ? -1 : 1;
        }
        int result = Field.CompareNonNull(left, right);
        return Descending ? -result : result;
    }

    internal string Signature => string.Concat(Field.Key, Descending ? ":1" : ":0", NullsFirst ? ":0" : ":1");
}
