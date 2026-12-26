using System.Management.Automation;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Binds a single Outlook source, output directory and options for mailbox migration.</summary>
public abstract class OfficeEmailMigrationSourceCmdlet : OfficeCmdlet, IDisposable {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Source PST file. Wildcards must resolve to one file.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path")]
    [SupportsWildcards]
    [ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact source PST file path.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    [ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>New migration bundle directory.</summary>
    [Parameter(Mandatory = true, Position = 1)]
    [ValidateNotNullOrEmpty]
    public string OutputDirectory { get; set; } = string.Empty;

    /// <summary>Publish the messages with their losses. Without it, known loss blocks the migration. The result lists up to 256 warnings; the manifest in the output directory holds the loss codes of every message.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <summary>
    /// Maximum number of source items to inspect during migration. The default is 1,000,000.
    /// The plan's CanMigrate result covers folder and destination checks. Conversion enforces this limit.
    /// If additional items remain, migration reports loss, which blocks publication.
    /// With -AllowLoss a verified bundle of the messages written within the limit is published.
    /// </summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int MaxItems { get; set; } = 1_000_000;

    /// <summary>
    /// During planning, checks for a checkpoint or an existing destination directory.
    /// Conversion verifies the retained data and checks that the source, destination, loss policy
    /// and item limit match the original migration.
    /// </summary>
    [Parameter]
    public SwitchParameter Resume { get; set; }

    /// <summary>Number of inspected items between checkpoints.</summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int CheckpointInterval { get; set; } = 128;

    /// <inheritdoc />
    protected sealed override void ProcessRecord() {
        bool literal = ParameterSetName == "LiteralPath";
        string input = literal ? LiteralPath : Path;
        IReadOnlyList<string> sources = OfficePath.ResolveInput(SessionState, input, literal);
        if (sources.Count != 1) {
            throw new PSArgumentException("The source path must resolve to one PST file.");
        }

        string destination = ResolveOutputDirectory(OutputDirectory);
        var options = new EmailStoreThunderbirdMigrationOptions { LossPolicy = AllowLoss.IsPresent ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail, MaxItems = MaxItems, Resume = Resume.IsPresent, CheckpointInterval = CheckpointInterval };
        ProcessSource(sources[0], destination, options, _stop.Token);
    }

    /// <summary>Executes the command against the resolved source and output.</summary>
    protected abstract void ProcessSource(string source, string destination, EmailStoreThunderbirdMigrationOptions options, CancellationToken token);

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();

    /// <summary>Releases the command-owned cancellation source.</summary>
    public void Dispose() => _stop.Dispose();
}
