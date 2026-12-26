namespace OfficeIMO.Email.Store;

/// <summary>Bounds and scope for reading folder-associated information (FAI).</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreAssociatedDataOptions {

    /// <summary>Folders to read. Only associated items are read, so the other item kinds must stay off.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope { IncludeRegularItems = false, IncludeAssociatedItems = true };

    /// <summary>Maximum associated messages read.</summary>
    public int MaxItems { get; set; } = 10_000;

    /// <summary>Maximum decoded root-property bytes for any one associated message.</summary>
    public long MaxDecodedPropertyBytes { get; set; } = 16 * 1024 * 1024;

    /// <summary>Maximum bytes accepted for any XML configuration stream.</summary>
    public int MaxXmlBytes { get; set; } = 4 * 1024 * 1024;

    /// <summary>Whether corrupt individual associated messages are reported and skipped.</summary>
    public bool ContinueOnError { get; set; } = true;

    internal EmailStoreAssociatedDataOptions Validated() {
        EmailStoreScope.Require(Scope, "Reading associated data", orphaned: false);
        if (Scope.IncludeRegularItems || !Scope.IncludeAssociatedItems)
            throw EmailStoreScope.Unsupported("Reading associated data", "covers only associated items, so set the folder on the default scope, as in Scope = { FolderId = id }");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedPropertyBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxXmlBytes);
        return this;
    }

}
