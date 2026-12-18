using System.Management.Automation;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Recovers the members of a damaged archive that pass their format's checks into a new archive.</summary>
/// <para>ZIP and TAR archives are scanned for member headers, so they recover without a central directory and past a
/// damaged member; a compressed TAR is decoded as far as its stream allows. 7z, RAR, CAB, MSI, ar, cpio and ISO archives
/// are read through their own directory, keeping every member that verifies. ZIP is rewritten as ZIP, TAR as TAR and the
/// other formats as ZIP. The new archive is published only when complete. The returned report lists the recovered
/// members and every skipped range or member with its reason; adjacent rejected TAR members share one range, whose reason
/// describes the first problem found in it. Recovery keeps what passes the checks its format allows: TAR stores no
/// content checksum, so a TAR member with a valid header and a complete but corrupted body is kept. A compressed TAR
/// whose stream is truncated or fails its own checksum still yields members, with the failure in DecodingError and only
/// Structure in their IntegrityChecks. Check DecodingError as well as each member's IntegrityChecks.</para>
/// <example><summary>Recover a ZIP whose central directory is missing.</summary>
/// <code>Repair-OfficeArchive -Path ./download.zip -OutputPath ./recovered.zip</code></example>
/// <example><summary>Recover a truncated .tar.gz and list what was skipped.</summary>
/// <code>$report = Repair-OfficeArchive -Path ./backup.tar.gz -OutputPath ./backup-recovered.tar.gz
/// $report.SkippedRanges | Format-Table Offset, Length, Reason</code></example>
[Cmdlet(VerbsDiagnostic.Repair, "OfficeArchive", SupportsShouldProcess = true, DefaultParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
[OutputType(typeof(ArchiveRecoveryResult))]
public sealed class RepairOfficeArchiveCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Path to the damaged archive, with FileSystem wildcard expansion. It must match one file.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Literal path to the damaged archive. Binds from the pipeline by property name, including FullName and PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = OfficeArchiveCmdletSupport.LiteralPathSet)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>The recovered archive to create, in the format the report's OutputFormat names. An existing file is replaced unless -NoClobber is given.</summary>
    [Parameter(Mandatory = true), ValidateNotNullOrEmpty]
    public string OutputPath { get; set; } = string.Empty;

    /// <summary>The damaged archive's format, when its start is too damaged to detect, for example Zip or TarGZip.</summary>
    [Parameter]
    public ArchiveFormat? Format { get; set; }

    /// <summary>Fails instead of replacing an existing output file.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Encoder effort for the recovered archive.</summary>
    [Parameter]
    public ArchiveCompressionLevel CompressionLevel { get; set; } = ArchiveCompressionLevel.Default;

    /// <summary>Finite input, entry and expansion limits, the ZIP legacy code page and an optional password.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveExtractionOptions))]
    public ArchiveExtractionOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName == OfficeArchiveCmdletSupport.LiteralPathSet;
        string input = literal ? LiteralPath : Path;
        try {
            string source = OfficeArchiveCmdletSupport.ResolveArchives(this, input, literal, single: true)[0];
            string destination = ResolveOutputPath(OutputPath);
            if (OfficePath.AreEquivalent(source, destination))
                throw new ArgumentException("Choose a separate output file so the original archive remains available for recovery.", nameof(OutputPath));
            if (!ShouldProcess(destination, "Write the members recovered from " + source)) return;
            ArchiveRecoveryResult? report = null;
            OfficeFile.Write(destination, output => {
                using var input = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.Read);
                report = ArchiveRecovery.Recover(input, output, Format, Options,
                    new ArchiveWriterOptions { CompressionLevel = CompressionLevel }, _stop.Token);
            }, NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace);
            WriteObject(report);
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException
            or UnauthorizedAccessException or ArgumentException or OfficeLimitExceededException) {
            ItemError(error, "archive-recovery-failed", input);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
