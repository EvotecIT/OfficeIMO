using System.Management.Automation;
using OfficeIMO.Email.Store;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Migrates a PST to a new, verified Thunderbird mailbox bundle with a durable checkpoint.</summary>
/// <example>
/// <summary>Migrate a local Outlook archive and return the report.</summary>
/// <code>$report = Convert-OfficeEmailStore -Path ./Archive.pst -OutputDirectory ./Migrated</code>
/// </example>
/// <example>
/// <summary>Start a migration with explicit settings and reuse them to resume from a checkpoint.</summary>
/// <code>$migration = @{ Path = './Archive.pst'; OutputDirectory = './Migrated'; AllowLoss = $true; MaxItems = 5000 }
/// Convert-OfficeEmailStore @migration
/// # After interruption, if the checkpoint exists:
/// Convert-OfficeEmailStore @migration -Resume</code>
/// </example>
[Cmdlet(VerbsData.Convert, "OfficeEmailStore", SupportsShouldProcess = true, DefaultParameterSetName = "Path")]
[OutputType(typeof(EmailStoreThunderbirdMigrationReport))]
public sealed class ConvertOfficeEmailStoreCommand : OfficeEmailMigrationSourceCmdlet {
    /// <inheritdoc />
    protected override void ProcessSource(string source, string destination, EmailStoreThunderbirdMigrationOptions options, CancellationToken token) {
        if (!ShouldProcess(destination, "Migrate and verify Outlook mailbox")) return;

        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(
            source, destination, options, cancellationToken: token);
        WriteObject(report);
        if (!report.IsCommitted) {
            ItemError(new InvalidOperationException("The mailbox migration did not publish. See the migration report diagnostics."),
                "mailbox-migration-not-committed", destination);
        }
    }
}
