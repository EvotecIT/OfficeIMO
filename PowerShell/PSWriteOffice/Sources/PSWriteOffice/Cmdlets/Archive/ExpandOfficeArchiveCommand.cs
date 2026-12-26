using System.Management.Automation;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Extracts verified archive members to a directory.</summary>
/// <para>The archive engine verifies the selected content before publishing the directory. Use -WhatIf to preview
/// publication or -Confirm to request confirmation before extraction. Select members by their portable relative names.
/// The result's Files collection lists the files that were published.</para>
/// <example><summary>Extract two named ZIP members to a new folder.</summary>
/// <code>Expand-OfficeArchive -Path ./documents.zip -OutputDirectory ./unpacked -Entry 'one.txt','notes/two.txt'</code></example>
/// <example><summary>Merge an archive into an existing folder, keeping newer local files.</summary>
/// <code>Expand-OfficeArchive -Path ./update.tar.gz -OutputDirectory ./site -Options @{ FileConflict = 'OverwriteIfNewer' }</code></example>
/// <example><summary>Extract an archive whose names clash on this platform and list what was renamed.</summary>
/// <code>(Expand-OfficeArchive -Path ./linux.tar.gz -OutputDirectory ./unpacked -Options @{ UnsupportedMembers = 'Rename' }).AdjustedMembers</code></example>
/// <example><summary>Extract a member from an ordered split ZIP.</summary>
/// <code>Expand-OfficeArchive -Path ./documents.z01 -AdditionalVolume ./documents.z02,./documents.zip -OutputDirectory ./unpacked -Entry 'report.pdf'</code></example>
[Cmdlet(VerbsData.Expand, "OfficeArchive", SupportsShouldProcess = true, DefaultParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
[OutputType(typeof(ArchiveExtractionResult))]
public sealed class ExpandOfficeArchiveCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Path to the archive or its first volume, with FileSystem wildcard expansion. It must match one file.</summary>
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

    /// <summary>The folder to extract into. Unless the options' FileConflict says otherwise, it must not exist or be empty.</summary>
    [Parameter(Mandatory = true), ValidateNotNullOrEmpty]
    public string OutputDirectory { get; set; } = string.Empty;

    /// <summary>One or more portable relative file paths. Use forward slashes even on Windows, for example reports/monthly.csv.
    /// Matching is exact and case-sensitive. Names with no match are skipped. The extractor checks every discovered member
    /// path before applying this filter, including unselected members. Unsafe paths, such as absolute ones or ones with .., always
    /// fail. Clashing and unsupported names of unselected members are ignored when UnsupportedMembers in Options is Skip or Rename, except in MSI
    /// packages, which always use Fail. When Options also selects files, both filters must match.
    /// Extraction fails when a selected member has an unsupported type. To skip TAR symbolic links with valid member names,
    /// list the regular files explicitly.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string[] Entry { get; set; } = Array.Empty<string>();

    /// <summary>Finite extraction limits, an optional password, opt-in passive prefix limits, and FileConflict: Fail (the default)
    /// requires an absent or empty folder; Skip, Overwrite and OverwriteIfNewer merge into it, deciding per file. The result's
    /// SkippedFiles lists the files kept. UnsupportedMembers decides about repeated names, names the platform does not allow and
    /// device records: Fail (the default), Skip or Rename. The result's AdjustedMembers lists them. MSI packages always use Fail.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveExtractionOptions))]
    public ArchiveExtractionOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName == OfficeArchiveCmdletSupport.LiteralPathSet;
        string input = literal ? LiteralPath : Path;
        try {
            string archive = OfficeArchiveCmdletSupport.ResolveArchives(this, input, literal, single: true)[0];
            string[] paths = OfficeArchiveCmdletSupport.Volumes(this, archive, AdditionalVolume);
            string destination = ResolveOutputDirectory(OutputDirectory);
            if (!ShouldProcess(destination, "Extract verified archive members")) return;
            var options = Options ?? new ArchiveExtractionOptions();
            // The caller's options object is restored after the call, so -Entry never changes it.
            Func<string, bool>? includeFile = options.IncludeFile;
            IProgress<ArchiveProgress>? reporter = options.Progress;
            var progress = new OfficeArchiveProgress(this, "Expand archive");
            options.Progress = progress;
            if (Entry.Length > 0) {
                var names = new HashSet<string>(Entry, StringComparer.Ordinal);
                options.IncludeFile = path => names.Contains(path) && (includeFile == null || includeFile(path));
            }
            try {
                WriteObject(ArchiveReader.Extract(paths, destination, options, _stop.Token));
            } finally {
                options.IncludeFile = includeFile;
                options.Progress = reporter;
                progress.Complete();
            }
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException or ArgumentException) {
            ItemError(error, "archive-extraction-failed", input);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
