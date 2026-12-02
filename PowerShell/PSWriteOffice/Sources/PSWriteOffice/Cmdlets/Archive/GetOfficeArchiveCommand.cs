using System.Management.Automation;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Lists archive members or runs the available integrity checks on their payloads.</summary>
/// <para>Inventory preserves source order and does not extract files. With -Verify, the result reports the checks that
/// passed and any unsupported or unreadable members. Supply additional volumes in their original order.</para>
/// <para>Pipe FileInfo objects from Get-Item or objects with a LiteralPath, FullName, or PSPath property to inspect their archives.</para>
/// <example><summary>Inspect a ZIP and verify one source ordinal.</summary>
/// <code>Get-OfficeArchive -LiteralPath ./documents.zip
/// Get-OfficeArchive -LiteralPath ./documents.zip -Verify -Ordinal 0</code></example>
/// <example><summary>Verify an ordered split ZIP.</summary>
/// <code>Get-OfficeArchive -LiteralPath ./documents.z01 -AdditionalVolume ./documents.z02,./documents.zip -VolumeFormat Zip -Verify</code></example>
/// <inputType type="System.IO.FileInfo">A file from Get-Item supplies FullName to LiteralPath.</inputType>
/// <inputType type="System.Management.Automation.PSObject">Supply a LiteralPath, FullName, or PSPath property.</inputType>
[Cmdlet(VerbsCommon.Get, "OfficeArchive")]
[OutputType(typeof(ArchiveInspectionEntry), typeof(ArchiveMemberVerification))]
public sealed class GetOfficeArchiveCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Literal path to the archive or its first volume. Binds from the pipeline by property name, including FullName and PSPath.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipelineByPropertyName = true)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Additional volume paths in archive order. Multiple paths default to RAR5 when VolumeFormat is omitted.</summary>
    [Parameter]
    public string[] AdditionalVolume { get; set; } = Array.Empty<string>();

    /// <summary>Container format for explicitly supplied volumes. Omit for automatic detection of a single archive.</summary>
    [Parameter]
    [ValidateSet(nameof(ArchiveFormat.Zip), nameof(ArchiveFormat.SevenZip), nameof(ArchiveFormat.Cab),
        nameof(ArchiveFormat.RarLegacy), nameof(ArchiveFormat.Rar5))]
    public ArchiveFormat? VolumeFormat { get; set; }

    /// <summary>Read each selected readable payload in full and run the available integrity checks. Use -Ordinal to limit
    /// the selection. Inspect IntegrityChecks on each result for the checks that passed. For a plain TAR, Status can be
    /// Verified with only Structure checks.</summary>
    [Parameter]
    public SwitchParameter Verify { get; set; }

    /// <summary>Distinct source ordinals from zero through the inventory count minus one, in requested order. Requires -Verify. Omit to verify every member. A repeated or out-of-range ordinal rejects the entire selection.</summary>
    [Parameter]
    public int[]? Ordinal { get; set; }

    /// <summary>Finite inspection limits, optional ZIP and 7z passwords, and opt-in passive prefix limits.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveInspectionOptions))]
    public ArchiveInspectionOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (!Verify && Ordinal != null) {
            InvalidArgument(new ArgumentException("Ordinal requires Verify."), LiteralPath);
            return;
        }
        try {
            string[] paths = ResolveVolumes(this, LiteralPath, AdditionalVolume);
            using ArchiveInspection inspection = paths.Length == 1 && VolumeFormat == null
                ? ArchiveInspector.Open(paths[0], Options, _stop.Token)
                : ArchiveInspector.OpenVolumes(VolumeFormat ?? ArchiveFormat.Rar5, paths, Options, _stop.Token);
            if (Verify) WriteObject(inspection.Verify(Ordinal, _stop.Token).Members, enumerateCollection: true);
            else WriteObject(inspection.Entries, enumerateCollection: true);
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException) {
            ItemError(error, "archive-inspection-failed", LiteralPath);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();

    internal static string[] ResolveVolumes(PSCmdlet command, string first, IEnumerable<string> additional) =>
        new[] { first }.Concat(additional).Select(path => OfficePath.ResolveInput(command.SessionState, path, literal: true).Single()).ToArray();
}
