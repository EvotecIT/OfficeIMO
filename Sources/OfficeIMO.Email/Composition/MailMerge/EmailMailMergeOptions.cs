namespace OfficeIMO.Email;

/// <summary>Controls how a message template is merged with records.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailMailMergeOptions {
    private CultureInfo _culture = CultureInfo.InvariantCulture;
    private int _maxBodyChars = 16 * 1024 * 1024;

    /// <summary>Gets or sets the culture used to format dates and numbers. The default is invariant culture.</summary>
    public CultureInfo Culture {
        get => _culture;
        set => _culture = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Gets or sets whether a field without a supplied value is removed from the message. By default its placeholder stays
    /// visible. Either way it is reported.
    /// </summary>
    public bool RemoveMissingFields { get; set; }

    /// <summary>
    /// Gets or sets whether the merge ends after the first record that could not be merged. By default the failure is
    /// reported in that record's result and the merge continues with the next record.
    /// </summary>
    public bool StopOnError { get; set; }

    /// <summary>Gets or sets the date of the merged messages, or null to use the time each one is created.</summary>
    public DateTimeOffset? Date { get; set; }

    /// <summary>
    /// Gets or sets the maximum length of one merged text or HTML body, in characters. A record whose repeated sections
    /// grow past it fails instead of using unlimited memory. No repeated section reads more rows than this.
    /// </summary>
    public int MaxBodyChars {
        get => _maxBodyChars;
        set => _maxBodyChars = value > 0 ? value : throw new ArgumentOutOfRangeException(nameof(value), "MaxBodyChars must be positive.");
    }

    internal EmailMailMergeOptions Copy() => (EmailMailMergeOptions)MemberwiseClone();
}
