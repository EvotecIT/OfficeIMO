using System.Management.Automation;
using OfficeIMO.Email.Store;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Plans an offline PST migration to a Thunderbird mailbox bundle without writing files.</summary>
/// <para>CanMigrate reports the outcome of source folder and destination checks. Convert-OfficeEmailStore counts items and enforces MaxItems during migration.</para>
/// <example>
/// <summary>Inspect the source folder count, destination and checkpoint paths.</summary>
/// <code>Get-OfficeEmailMigrationPlan -LiteralPath './Archive[2026].pst' -OutputDirectory ./Migrated</code>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeEmailMigrationPlan", DefaultParameterSetName = "Path")]
[OutputType(typeof(EmailStoreMailboxMigrationPlan))]
public sealed class GetOfficeEmailMigrationPlanCommand : OfficeEmailMigrationSourceCmdlet {
    /// <inheritdoc />
    protected override void ProcessSource(string source, string destination, EmailStoreMailboxMigrationOptions options, CancellationToken token) {
        WriteObject(EmailStoreConverter.PlanMailboxMigration(source, destination, options, token));
    }
}
