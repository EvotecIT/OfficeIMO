using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>One mismatched or unreadable item found during destination verification.</summary>
public sealed class EmailStorePstVerificationIssue {
    internal EmailStorePstVerificationIssue(string sourceItemId, string destinationItemId,
        bool isAssociated, string code, IReadOnlyList<EmailSemanticDifference> differences) {
        SourceItemId = new EmailStoreItemId(sourceItemId);
        DestinationItemId = new EmailStoreItemId(destinationItemId);
        IsAssociated = isAssociated;
        Code = code;
        Differences = differences;
    }

    /// <summary>Stable source-session item identifier.</summary>
    public EmailStoreItemId SourceItemId { get; }

    /// <summary>Stable destination PST item identifier.</summary>
    public EmailStoreItemId DestinationItemId { get; }

    /// <summary>Whether the item is folder-associated information.</summary>
    public bool IsAssociated { get; }

    /// <summary>Stable issue code.</summary>
    public string Code { get; }

    /// <summary>Value-free semantic differences when both documents were available for comparison.</summary>
    public IReadOnlyList<EmailSemanticDifference> Differences { get; }
}
