using System.Management.Automation;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Extracts verified archive members to a new or empty directory.</summary>
/// <para>The archive engine verifies the selected content before publishing the directory. Use -WhatIf to preview
/// publication or -Confirm to request confirmation before extraction. Select members by their portable relative names.
/// The result's Files collection lists the files that were published.</para>
/// <example><summary>Extract two named ZIP members to a new folder.</summary>
/// <code>Expand-OfficeArchive -LiteralPath ./documents.zip -Destination ./unpacked -Entry 'one.txt','notes/two.txt'</code></example>
/// <example><summary>Extract a member from an ordered split ZIP.</summary>
/// <code>Expand-OfficeArchive -LiteralPath ./documents.z01 -AdditionalVolume ./documents.z02,./documents.zip -VolumeFormat Zip -Destination ./unpacked -Entry 'report.pdf'</code></example>
[Cmdlet(VerbsData.Expand, "OfficeArchive", SupportsShouldProcess = true)]
[OutputType(typeof(ArchiveExtractionResult))]
public sealed class ExpandOfficeArchiveCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Literal path to the archive or its first volume.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Additional volume paths in archive order. Multiple paths default to RAR5 when VolumeFormat is omitted.</summary>
    [Parameter]
    public string[] AdditionalVolume { get; set; } = Array.Empty<string>();

    /// <summary>Container format for explicitly supplied volumes. Omit for automatic detection of a single archive.</summary>
    [Parameter]
    [ValidateSet(nameof(ArchiveFormat.Zip), nameof(ArchiveFormat.SevenZip), nameof(ArchiveFormat.Cab),
        nameof(ArchiveFormat.RarLegacy), nameof(ArchiveFormat.Rar5))]
    public ArchiveFormat? VolumeFormat { get; set; }

    /// <summary>Path to a directory that does not exist or is empty. Extraction rejects a nonempty directory.</summary>
    [Parameter(Mandatory = true), ValidateNotNullOrEmpty]
    public string Destination { get; set; } = string.Empty;

    /// <summary>One or more portable relative file paths. Use forward slashes even on Windows, for example reports/monthly.csv.
    /// Matching is exact and case-sensitive. Names with no match are skipped. The extractor validates every discovered member
    /// path before applying this filter, including unselected members. When Options also selects files, both filters must match.
    /// Extraction fails when a selected member has an unsupported type. To skip TAR symbolic links with valid member names,
    /// list the regular files explicitly.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string[] Entry { get; set; } = Array.Empty<string>();

    /// <summary>Finite extraction limits, optional ZIP and 7z passwords, and opt-in passive prefix limits.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveExtractionOptions))]
    public ArchiveExtractionOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            string[] paths = GetOfficeArchiveCommand.ResolveVolumes(this, LiteralPath, AdditionalVolume);
            string destination = ResolveOutputDirectory(Destination);
            if (!ShouldProcess(destination, "Extract verified archive members")) return;
            var options = Options ?? new ArchiveExtractionOptions();
            if (Entry.Length > 0) {
                var names = new HashSet<string>(Entry, StringComparer.Ordinal);
                Func<string, bool>? includeFile = options.IncludeFile;
                options = options.WithFileSelection(path => names.Contains(path) && (includeFile == null || includeFile(path)));
            }
            WriteObject(paths.Length == 1 && VolumeFormat == null
                ? ArchiveExtractor.Extract(paths[0], destination, options, _stop.Token)
                : ArchiveExtractor.ExtractVolumes(VolumeFormat ?? ArchiveFormat.Rar5, paths, destination, options, _stop.Token));
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException) {
            ItemError(error, "archive-extraction-failed", LiteralPath);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
