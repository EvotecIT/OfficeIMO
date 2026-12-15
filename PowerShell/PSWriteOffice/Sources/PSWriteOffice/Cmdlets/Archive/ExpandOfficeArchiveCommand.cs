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
/// <code>Expand-OfficeArchive -LiteralPath ./documents.zip -Destination ./unpacked -Entry 'one.txt','notes/two.txt'</code></example>
/// <example><summary>Merge an archive into an existing folder, keeping newer local files.</summary>
/// <code>Expand-OfficeArchive -LiteralPath ./update.tar.gz -Destination ./site -Overwrite OverwriteIfNewer</code></example>
/// <example><summary>Extract a member from an ordered split ZIP.</summary>
/// <code>Expand-OfficeArchive -LiteralPath ./documents.z01 -AdditionalVolume ./documents.z02,./documents.zip -Destination ./unpacked -Entry 'report.pdf'</code></example>
[Cmdlet(VerbsData.Expand, "OfficeArchive", SupportsShouldProcess = true)]
[OutputType(typeof(ArchiveExtractionResult))]
public sealed class ExpandOfficeArchiveCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Literal path to the archive or its first volume.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Additional volume paths in archive order. The format is detected from the first volume.</summary>
    [Parameter]
    public string[] AdditionalVolume { get; set; } = Array.Empty<string>();

    /// <summary>Path to the destination directory. Unless -Overwrite says otherwise, it must not exist or be empty.</summary>
    [Parameter(Mandatory = true), ValidateNotNullOrEmpty]
    public string Destination { get; set; } = string.Empty;

    /// <summary>One or more portable relative file paths. Use forward slashes even on Windows, for example reports/monthly.csv.
    /// Matching is exact and case-sensitive. Names with no match are skipped. The extractor validates every discovered member
    /// path before applying this filter, including unselected members. When Options also selects files, both filters must match.
    /// Extraction fails when a selected member has an unsupported type. To skip TAR symbolic links with valid member names,
    /// list the regular files explicitly.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string[] Entry { get; set; } = Array.Empty<string>();

    /// <summary>What to do when the destination already holds files: Fail (the default) requires an absent or empty folder;
    /// Skip, Overwrite and OverwriteIfNewer merge into it, deciding per file. The result's SkippedFiles lists the files kept.</summary>
    [Parameter]
    public ArchiveExtractionOverwrite Overwrite { get; set; } = ArchiveExtractionOverwrite.Fail;

    /// <summary>Finite extraction limits, an optional password, and opt-in passive prefix limits.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveExtractionOptions))]
    public ArchiveExtractionOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            string[] paths = GetOfficeArchiveCommand.ResolveVolumes(this, LiteralPath, AdditionalVolume);
            string destination = ResolveOutputDirectory(Destination);
            if (!ShouldProcess(destination, "Extract verified archive members")) return;
            var options = Options ?? new ArchiveExtractionOptions();
            // The caller's options object is restored after the call, so -Entry never changes it.
            Func<string, bool>? includeFile = options.IncludeFile;
            ArchiveExtractionOverwrite overwrite = options.FileConflict;
            IProgress<ArchiveProgress>? reporter = options.Progress;
            var progress = new OfficeArchiveProgress(this, "Expand archive");
            if (MyInvocation.BoundParameters.ContainsKey(nameof(Overwrite))) options.FileConflict = Overwrite;
            options.Progress = progress;
            if (Entry.Length > 0) {
                var names = new HashSet<string>(Entry, StringComparer.Ordinal);
                options.IncludeFile = path => names.Contains(path) && (includeFile == null || includeFile(path));
            }
            try {
                WriteObject(ArchiveReader.Extract(paths, destination, options, _stop.Token));
            } finally {
                options.IncludeFile = includeFile;
                options.FileConflict = overwrite;
                options.Progress = reporter;
                progress.Complete();
            }
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException) {
            ItemError(error, "archive-extraction-failed", LiteralPath);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
