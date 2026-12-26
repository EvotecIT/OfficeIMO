namespace OfficeIMO.Email.Store;

/// <summary>Scope and safety bounds for email-store validation.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreValidationOptions {
    /// <summary>Validation depth.</summary>
    public EmailStoreValidationMode Mode { get; set; } = EmailStoreValidationMode.Summaries;

    /// <summary>Items to validate. The default also checks orphaned items the source still holds.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope { IncludeOrphanedItems = true };

    /// <summary>Maximum item references examined.</summary>
    public int MaxItems { get; set; } = 100_000;

    /// <summary>
    /// Whether PST/OST page and block trailers, CRCs, signatures, identifiers, lengths, and bounds are verified.
    /// This is opt-in because it reads each selected structure rather than only the data needed for browsing.
    /// </summary>
    public bool VerifyStructuralIntegrity { get; set; }

    /// <summary>Maximum B-tree and free-map pages examined by structural validation.</summary>
    public int MaxStructuralPages { get; set; } = 100_000;

    /// <summary>Maximum BBT-referenced blocks examined by structural validation.</summary>
    public int MaxStructuralBlocks { get; set; } = 100_000;

    /// <summary>Maximum page, payload, and trailer bytes read by structural validation.</summary>
    public long MaxStructuralBytes { get; set; } = 1024L * 1024 * 1024;

    internal EmailStoreValidationOptions Validated() {
        EmailStoreScope.Require(Scope, "Store validation");
        if (!Enum.IsDefined(typeof(EmailStoreValidationMode), Mode)) {
            throw new ArgumentOutOfRangeException(nameof(Mode));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxStructuralPages);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxStructuralBlocks);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxStructuralBytes);
        return this;
    }
}
