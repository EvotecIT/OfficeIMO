namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    /// <summary>Checks an Outlook PST and a proposed Thunderbird mailbox destination without writing files.</summary>
    public static EmailStoreThunderbirdMigrationPlan PlanThunderbirdMigration(string sourcePath, string destinationDirectory,
        EmailStoreThunderbirdMigrationOptions? options = null, CancellationToken cancellationToken = default) =>
        new ThunderbirdMailboxMigration(sourcePath, destinationDirectory,
            EmailStoreThunderbirdMigrationOptions.Snapshot(options)).Plan(cancellationToken);

    /// <summary>
    /// Exports an Outlook PST into a verified Thunderbird Local Folders bundle. Cancellation retains the
    /// last durable checkpoint for an explicit resume. The source and existing destination are left untouched.
    /// </summary>
    public static EmailStoreThunderbirdMigrationReport MigrateToThunderbird(string sourcePath, string destinationDirectory,
        EmailStoreThunderbirdMigrationOptions? options = null, CancellationToken cancellationToken = default) =>
        new ThunderbirdMailboxMigration(sourcePath, destinationDirectory,
            EmailStoreThunderbirdMigrationOptions.Snapshot(options)).Run(cancellationToken);

    /// <summary>Reopens a published Thunderbird bundle and checks each mailbox against its migration manifest.</summary>
    public static EmailStoreThunderbirdMigrationVerification VerifyThunderbirdMigration(string destinationDirectory,
        CancellationToken cancellationToken = default) =>
        ThunderbirdMailboxMigration.VerifyPublished(destinationDirectory, cancellationToken);
}
