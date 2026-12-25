namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    /// <summary>Checks an Outlook PST and a proposed Thunderbird mailbox destination without writing files.</summary>
    public static EmailStoreMailboxMigrationPlan PlanThunderbirdMigration(string sourcePath, string destinationDirectory,
        EmailStoreMailboxMigrationOptions? options = null, CancellationToken cancellationToken = default) =>
        new ThunderbirdMailboxMigration(sourcePath, destinationDirectory,
            (options ?? new EmailStoreMailboxMigrationOptions()).Validated()).Plan(cancellationToken);

    /// <summary>
    /// Exports an Outlook PST into a verified Thunderbird Local Folders bundle. Cancellation retains the
    /// last durable checkpoint for an explicit resume. The source and existing destination are left untouched.
    /// </summary>
    public static EmailStoreMailboxMigrationReport MigrateToThunderbird(string sourcePath, string destinationDirectory,
        EmailStoreMailboxMigrationOptions? options = null, IProgress<EmailStoreMailboxMigrationProgress>? progress = null,
        CancellationToken cancellationToken = default) =>
        new ThunderbirdMailboxMigration(sourcePath, destinationDirectory,
            (options ?? new EmailStoreMailboxMigrationOptions()).Validated()).Run(progress, cancellationToken);

    /// <summary>Reopens a published Thunderbird bundle and checks each mailbox against its migration manifest.</summary>
    public static EmailStoreMailboxMigrationVerification VerifyThunderbirdMigration(string destinationDirectory,
        CancellationToken cancellationToken = default) =>
        ThunderbirdMailboxMigration.VerifyPublished(destinationDirectory, cancellationToken);
}
