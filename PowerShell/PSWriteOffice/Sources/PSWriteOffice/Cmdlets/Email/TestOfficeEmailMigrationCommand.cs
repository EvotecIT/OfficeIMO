using System.Management.Automation;
using OfficeIMO.Email.Store;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Reopens a published mailbox bundle and verifies its contents against the migration manifest.</summary>
/// <example>
/// <summary>Check the published bundle and return its reconciliation counts.</summary>
/// <code>Test-OfficeEmailMigration -LiteralPath ./Migrated</code>
/// </example>
/// <example>
///   <summary>Verify a mailbox in a script.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>if (-not (Test-OfficeEmailMigration -LiteralPath Migrated -Quiet)) { throw 'Mailbox verification failed.' }</code>
///   <para>Stops the script if the published mailbox cannot be verified.</para>
/// </example>
[Cmdlet(VerbsDiagnostic.Test, "OfficeEmailMigration", DefaultParameterSetName = "Path")]
[OutputType(typeof(EmailStoreMailboxMigrationVerification), typeof(bool))]
public sealed class TestOfficeEmailMigrationCommand : OfficeCmdlet, IDisposable {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Published bundle directory. Wildcards may select more than one bundle.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path")]
    [SupportsWildcards]
    [ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact published bundle directory.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    [ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Returns one Boolean per resolved bundle. Check each result when a wildcard selects several bundles.</summary>
    [Parameter]
    public SwitchParameter Quiet { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName == "LiteralPath";
        foreach (string path in OfficePath.ResolveInput(SessionState, literal ? LiteralPath : Path, literal, allowDirectory: true)) {
            EmailStoreMailboxMigrationVerification report = EmailStoreConverter.VerifyMailboxMigration(path, _stop.Token);
            WriteObject(Quiet.IsPresent ? (object)report.IsSuccessful : report);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();

    /// <summary>Releases the command-owned cancellation source.</summary>
    public void Dispose() => _stop.Dispose();
}
