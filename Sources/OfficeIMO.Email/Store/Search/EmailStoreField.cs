namespace OfficeIMO.Email.Store;

/// <summary>Typed field that can participate in the filter and the order of an <see cref="EmailStoreQuery"/>.</summary>
public abstract class EmailStoreField {
    internal EmailStoreField(string key, string displayName, Type valueType) {
        ArgumentException.ThrowIfNullOrWhiteSpace(key);
        Key = key;
        DisplayName = string.IsNullOrWhiteSpace(displayName) ? key : displayName;
        ValueType = valueType ?? throw new ArgumentNullException(nameof(valueType));
    }

    /// <summary>Stable vocabulary key used in search checkpoints.</summary>
    public string Key { get; }

    /// <summary>Human-readable name.</summary>
    public string DisplayName { get; }

    /// <summary>CLR type of the value.</summary>
    public Type ValueType { get; }

    internal abstract object? Read(EmailStoreQueryRow row);
    internal abstract int CompareNonNull(object left, object right);

    /// <inheritdoc />
    public override string ToString() => Key;
}

/// <summary>Typed Store field with comparison-filter helpers.</summary>
/// <typeparam name="T">Type of the value.</typeparam>
public class EmailStoreField<T> : EmailStoreField {
    private readonly Func<EmailStoreQueryRow, T> _selector;
    private readonly IComparer<T> _comparer;

    internal EmailStoreField(string key, string displayName, Func<EmailStoreQueryRow, T> selector,
        IComparer<T>? comparer = null)
        : base(key, displayName, typeof(T)) {
        _selector = selector ?? throw new ArgumentNullException(nameof(selector));
        _comparer = comparer ?? Comparer<T>.Default;
    }

    /// <summary>Tests ordinal/typed equality according to this field's vocabulary comparer.</summary>
    public EmailStoreFilter EqualTo(T value) => EmailStoreFilter.Comparison(this, EmailStoreComparisonOperator.Equal, value);

    /// <summary>Tests inequality according to this field's vocabulary comparer.</summary>
    public EmailStoreFilter NotEqualTo(T value) => EmailStoreFilter.Comparison(this, EmailStoreComparisonOperator.NotEqual, value);

    /// <summary>Tests whether the field sorts after the supplied value.</summary>
    public EmailStoreFilter GreaterThan(T value) => EmailStoreFilter.Comparison(this, EmailStoreComparisonOperator.GreaterThan, value);

    /// <summary>Tests whether the field sorts at or after the supplied value.</summary>
    public EmailStoreFilter GreaterThanOrEqualTo(T value) => EmailStoreFilter.Comparison(this, EmailStoreComparisonOperator.GreaterThanOrEqual, value);

    /// <summary>Tests whether the field sorts before the supplied value.</summary>
    public EmailStoreFilter LessThan(T value) => EmailStoreFilter.Comparison(this, EmailStoreComparisonOperator.LessThan, value);

    /// <summary>Tests whether the field sorts at or before the supplied value.</summary>
    public EmailStoreFilter LessThanOrEqualTo(T value) => EmailStoreFilter.Comparison(this, EmailStoreComparisonOperator.LessThanOrEqual, value);

    /// <summary>Tests whether the field is null.</summary>
    public EmailStoreFilter IsNull() => EmailStoreFilter.Comparison(this, EmailStoreComparisonOperator.IsNull, null);

    /// <summary>Tests whether the field is non-null.</summary>
    public EmailStoreFilter IsNotNull() => EmailStoreFilter.Comparison(this, EmailStoreComparisonOperator.IsNotNull, null);

    /// <summary>Tests membership using the field's vocabulary comparer.</summary>
    public EmailStoreFilter In(params T[] values) => EmailStoreFilter.In(this, values ?? throw new ArgumentNullException(nameof(values)));

    internal override object? Read(EmailStoreQueryRow row) => _selector(row);

    internal override int CompareNonNull(object left, object right) => _comparer.Compare((T)left, (T)right);
}

/// <summary>String Store field with explicit case-insensitive matching helpers.</summary>
public sealed class EmailStoreStringField : EmailStoreField<string?> {
    internal EmailStoreStringField(string key, string displayName, Func<EmailStoreQueryRow, string?> selector)
        : base(key, displayName, selector, StringComparer.OrdinalIgnoreCase) {
    }

    /// <summary>Tests for a case-insensitive substring.</summary>
    public EmailStoreFilter Contains(string value) => EmailStoreFilter.String(this, EmailStoreStringOperator.Contains, value);

    /// <summary>Tests for a case-insensitive prefix.</summary>
    public EmailStoreFilter StartsWith(string value) => EmailStoreFilter.String(this, EmailStoreStringOperator.StartsWith, value);

    /// <summary>Tests for a case-insensitive suffix.</summary>
    public EmailStoreFilter EndsWith(string value) => EmailStoreFilter.String(this, EmailStoreStringOperator.EndsWith, value);
}

internal sealed class EmailStoreQueryRow {
    internal EmailStoreQueryRow(EmailStoreItemReference reference, EmailStoreItemSummary summary,
        EmailStoreTextFields matchedFields = EmailStoreTextFields.None, string? snippet = null) {
        Reference = reference;
        Summary = summary;
        MatchedFields = matchedFields;
        Snippet = snippet;
    }

    internal EmailStoreItemReference Reference { get; }
    internal EmailStoreItemSummary Summary { get; }
    internal EmailStoreTextFields MatchedFields { get; }
    internal string? Snippet { get; }
}
