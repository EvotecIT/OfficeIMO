using System.Management.Automation;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Lists the members of an archive.</summary>
/// <para>Members are returned in stored order without extracting anything. Path is the portable member path with forward
/// slashes; directory paths end in a slash. Supply additional volumes in their original order.</para>
/// <example><summary>List the PDF files in a TAR.</summary>
/// <code>Get-OfficeArchiveEntry -LiteralPath ./reports.tar.gz -Path '*.pdf'</code></example>
/// <inputType type="System.IO.FileInfo">A file from Get-Item supplies FullName to LiteralPath.</inputType>
/// <example>
///   <summary>List matching files.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-OfficeArchiveEntry -LiteralPath ./reports.tar.gz -Path '*.pdf' -Kind File</code>
///   <para>Filter members by path pattern and kind.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeArchiveEntry")]
[OutputType(typeof(ArchiveEntry))]
public sealed class GetOfficeArchiveEntryCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Literal path to the archive or its first volume. Binds from the pipeline by property name, including FullName and PSPath.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipelineByPropertyName = true)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Additional volume paths in archive order.</summary>
    [Parameter]
    public string[] AdditionalVolume { get; set; } = Array.Empty<string>();

    /// <summary>Member path patterns with wildcards, matched case-insensitively against the path without a directory's trailing slash.</summary>
    [Parameter(Position = 1)]
    public string[]? Path { get; set; }

    /// <summary>Returns only members of these kinds.</summary>
    [Parameter]
    public ArchiveEntryKind[]? Kind { get; set; }

    /// <summary>Finite inspection limits and an optional password.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveReaderOptions))]
    public ArchiveReaderOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            string[] paths = GetOfficeArchiveCommand.ResolveVolumes(this, LiteralPath, AdditionalVolume);
            using ArchiveReader inspection = ArchiveReader.Open(paths, Options, _stop.Token);
            WildcardPattern[]? patterns = Path?.Select(pattern => new WildcardPattern(OfficeArchiveCmdletSupport.Normalize(pattern), WildcardOptions.IgnoreCase)).ToArray();
            foreach (ArchiveEntry entry in inspection.Entries) {
                if (Kind != null && !Kind.Contains(entry.Kind)) continue;
                string name = OfficeArchiveCmdletSupport.Normalize(entry.Path);
                if (patterns != null && !patterns.Any(pattern => pattern.IsMatch(name))) continue;
                WriteObject(entry);
            }
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException) {
            ItemError(error, "archive-inspection-failed", LiteralPath);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
