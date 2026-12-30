using System.Management.Automation;
using System.Text;
using OfficeIMO.Reader;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Reader;

/// <summary>Creates common read, detection, package and folder policies for document readers.</summary>
/// <example><summary>Read text without derived Markdown or assets.</summary>
/// <code>Read-OfficeDocument ./Report.docx -As Text -Options (New-OfficeDocumentReaderOptions -Projection TextAndMetadata)</code></example>
/// <example><summary>Reuse a configured reader for a folder crawl.</summary>
/// <code>$options = New-OfficeDocumentReaderOptions -DetectionMode PreferContent -MaxTraversalEntries 50000
/// $reader = New-OfficeDocumentReader -Options $options
/// Read-OfficeDocument ./Reports -Recurse -Reader $reader</code></example>
[Cmdlet(VerbsCommon.New, "OfficeDocumentReaderOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(ReaderOptions))]
public sealed class NewOfficeDocumentReaderOptionsCommand : PSCmdlet {
    /// <summary>Derived representations to retain.</summary>
    [Parameter] public ReaderProjection Projection { get; set; } = ReaderProjection.Full;
    /// <summary>How extension and content evidence select the format handler.</summary>
    [Parameter] public ReaderDetectionMode DetectionMode { get; set; } = ReaderDetectionMode.ContentWhenUnknown;
    /// <summary>Maximum prefix bytes inspected during content detection.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxDetectionProbeBytes { get; set; }
    /// <summary>Maximum archive entries inspected during format detection.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxDetectionContainerEntries { get; set; }
    /// <summary>Maximum uncompressed bytes in one Office package part.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long? MaxPartUncompressedBytes { get; set; }
    /// <summary>Maximum combined uncompressed bytes in an Office package.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long? MaxTotalUncompressedBytes { get; set; }
    /// <summary>Maximum retained Office image assets; zero retains none.</summary>
    [Parameter] [ValidateRange(0, int.MaxValue)] public int? MaxImageAssets { get; set; }
    /// <summary>Maximum bytes retained for one Office image asset.</summary>
    [Parameter] [ValidateRange(0, long.MaxValue)] public long? MaxImageAssetBytes { get; set; }
    /// <summary>Maximum combined retained Office image payload bytes.</summary>
    [Parameter] [ValidateRange(0, long.MaxValue)] public long? MaxTotalImageAssetBytes { get; set; }
    /// <summary>Maximum placements retained for one Office image relationship.</summary>
    [Parameter] [ValidateRange(0, int.MaxValue)] public int? MaxImagePlacementsPerRelationship { get; set; }
    /// <summary>Maximum raw file-system entries inspected before filtering.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxTraversalEntries { get; set; }
    /// <summary>Follow links and junctions during folder traversal. Native format admission rules still apply.</summary>
    [Parameter] public SwitchParameter FollowSymlink { get; set; }
    /// <summary>Do not sort folder traversal results.</summary>
    [Parameter] public SwitchParameter NoDeterministicOrder { get; set; }
    /// <summary>Text encoding for sources without a byte-order mark.</summary>
    [Parameter] [OfficeEncodingTransformation] public Encoding? Encoding { get; set; }
    /// <summary>Reject invalid byte sequences instead of replacing them.</summary>
    [Parameter] public SwitchParameter FailOnInvalidTextBytes { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new ReaderOptions { Projection = Projection, DetectionMode = DetectionMode, ThrowOnInvalidTextBytes = FailOnInvalidTextBytes };
        if (Encoding != null) options.TextEncoding = (Encoding)Encoding.Clone();
        if (MaxDetectionProbeBytes.HasValue) options.DetectionMaxProbeBytes = MaxDetectionProbeBytes.Value;
        if (MaxDetectionContainerEntries.HasValue) options.DetectionMaxContainerEntries = MaxDetectionContainerEntries.Value;
        if (MaxPartUncompressedBytes.HasValue) options.OpenXmlMaxPartUncompressedBytes = MaxPartUncompressedBytes;
        if (MaxTotalUncompressedBytes.HasValue) options.OpenXmlMaxTotalUncompressedBytes = MaxTotalUncompressedBytes;
        if (MaxImageAssets.HasValue) options.MaxOpenXmlImageAssets = MaxImageAssets;
        if (MaxImageAssetBytes.HasValue) options.MaxOpenXmlImageAssetBytes = MaxImageAssetBytes;
        if (MaxTotalImageAssetBytes.HasValue) options.MaxOpenXmlImageTotalAssetBytes = MaxTotalImageAssetBytes;
        if (MaxImagePlacementsPerRelationship.HasValue) options.MaxOpenXmlImagePlacementsPerRelationship = MaxImagePlacementsPerRelationship;
        if (MaxTraversalEntries.HasValue || MyInvocation.BoundParameters.ContainsKey(nameof(FollowSymlink)) || MyInvocation.BoundParameters.ContainsKey(nameof(NoDeterministicOrder))) {
            // The caller chose no file limit, so the 500 files of the reading cmdlets apply.
            options.FolderOptions = new ReaderFolderOptions { MaxFiles = 500, Recurse = false, SkipReparsePoints = !FollowSymlink, DeterministicOrder = !NoDeterministicOrder };
            if (MaxTraversalEntries.HasValue) options.FolderOptions.MaxTraversalEntries = MaxTraversalEntries.Value;
        }
        WriteObject(options);
    }
}
