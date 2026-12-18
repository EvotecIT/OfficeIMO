using System.Management.Automation;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Summarizes an archive or runs the available integrity checks on its members.</summary>
/// <para>The summary reports the detected format, volume count, input size and the number and total size of its members,
/// without extracting anything. Use Get-OfficeArchiveEntry to list the members. With -Verify, the result reports the checks
/// that passed and any unsupported or unreadable members. Supply additional volumes in their original order.</para>
/// <para>Pipe paths, FileInfo objects from Get-Item, or objects with a LiteralPath, FullName, or PSPath property to inspect their archives.</para>
/// <example><summary>Summarize a ZIP and verify one source ordinal.</summary>
/// <code>Get-OfficeArchive -Path ./documents.zip
/// Get-OfficeArchive -Path ./documents.zip -Verify -Ordinal 0</code></example>
/// <example><summary>Verify an ordered split ZIP.</summary>
/// <code>Get-OfficeArchive -Path ./documents.z01 -AdditionalVolume ./documents.z02,./documents.zip -Verify</code></example>
/// <inputType type="System.String">A path, with wildcards, binds to Path.</inputType>
/// <inputType type="System.IO.FileInfo">A file from Get-Item supplies FullName to LiteralPath.</inputType>
/// <inputType type="System.Management.Automation.PSObject">Supply a LiteralPath, FullName, or PSPath property.</inputType>
[Cmdlet(VerbsCommon.Get, "OfficeArchive", DefaultParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
[OutputType(typeof(PSObject), typeof(ArchiveMemberVerification))]
public sealed class GetOfficeArchiveCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Path to the archive or its first volume, with FileSystem wildcard expansion. Each matching archive is summarized.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Literal path to the archive or its first volume. Binds from the pipeline by property name, including FullName and PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = OfficeArchiveCmdletSupport.LiteralPathSet)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Additional volume paths in archive order. The format is detected from the first volume.</summary>
    [Parameter]
    public string[] AdditionalVolume { get; set; } = Array.Empty<string>();

    /// <summary>Read each selected readable payload in full and run the available integrity checks. Use -Ordinal to limit
    /// the selection. Inspect IntegrityChecks on each result for the checks that passed. For a plain TAR, Status can be
    /// Verified with only Structure checks.</summary>
    [Parameter]
    public SwitchParameter Verify { get; set; }

    /// <summary>Distinct source ordinals from zero through the inventory count minus one, in requested order. Requires -Verify. Omit to verify every member. A repeated or out-of-range ordinal rejects the entire selection.</summary>
    [Parameter]
    public int[]? Ordinal { get; set; }

    /// <summary>Finite inspection limits, an optional password, and opt-in passive prefix limits.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveReaderOptions))]
    public ArchiveReaderOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string input = ParameterSetName == OfficeArchiveCmdletSupport.LiteralPathSet ? LiteralPath : Path;
        if (!Verify && Ordinal != null) {
            InvalidArgument(new ArgumentException("Ordinal requires Verify."), input);
            return;
        }
        IReadOnlyList<string> archives;
        try {
            archives = OfficeArchiveCmdletSupport.ResolveArchives(this, input, ParameterSetName == OfficeArchiveCmdletSupport.LiteralPathSet, AdditionalVolume.Length > 0);
        } catch (Exception error) when (IsInputError(error)) {
            ItemError(error, "archive-inspection-failed", input);
            return;
        }
        foreach (string archive in archives) {
            try {
                string[] paths = OfficeArchiveCmdletSupport.Volumes(this, archive, AdditionalVolume);
                using ArchiveReader inspection = ArchiveReader.Open(paths, Options, _stop.Token);
                if (Verify) WriteObject(inspection.Verify(Ordinal, _stop.Token).Members, enumerateCollection: true);
                else WriteObject(Summary(paths[0], inspection));
            } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
                return;
            } catch (Exception error) when (IsInputError(error)) {
                ItemError(error, "archive-inspection-failed", archive);
            }
        }
    }

    private static bool IsInputError(Exception error) =>
        error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException or ArgumentException;

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();

    private static PSObject Summary(string path, ArchiveReader inspection) {
        var summary = new PSObject();
        summary.Properties.Add(new PSNoteProperty("Path", path));
        summary.Properties.Add(new PSNoteProperty("Format", inspection.Format));
        summary.Properties.Add(new PSNoteProperty("VolumeCount", inspection.VolumeCount));
        summary.Properties.Add(new PSNoteProperty("InputLength", inspection.InputLength));
        summary.Properties.Add(new PSNoteProperty("EntryCount", inspection.Entries.Count));
        summary.Properties.Add(new PSNoteProperty("FileCount", inspection.Entries.Count(entry => entry.Kind == ArchiveEntryKind.File)));
        summary.Properties.Add(new PSNoteProperty("Length", inspection.Entries.Where(entry => entry.Kind == ArchiveEntryKind.File).Sum(entry => entry.Length)));
        summary.TypeNames.Insert(0, "PSWriteOffice.ArchiveSummary");
        return summary;
    }
}
