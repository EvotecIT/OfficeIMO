using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Runs reusable PDF output and heterogeneous intake workflows.</summary>
public interface IOfficeOutputWorkflowRunner {
    /// <summary>Exports selected PDF pages into a validated image folder.</summary>
    Task<PdfPageImageExportResult> ExportPdfPagesAsync(
        PdfPageImageExportRequest request,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default);

    /// <summary>Normalizes supported inputs and assembles them into one validated PDF.</summary>
    Task<PdfAssemblyResult> AssemblePdfAsync(
        PdfAssemblyRequest request,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default);
}

/// <summary>Request to export selected PDF pages into one newly published folder.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfPageImageExportRequest {
    /// <summary>Caller-provided request identifier.</summary>
    public string Id { get; set; } = Guid.NewGuid().ToString("N");

    /// <summary>Source PDF file.</summary>
    public required string InputPath { get; set; }

    /// <summary>Optional provider stream access for the original input reference.</summary>
    public OfficeWorkflowStreamInput? InputStream { get; set; }

    /// <summary>Requested output folder. Local folders publish as a unit; provider folders publish verified files individually.</summary>
    public required string OutputDirectory { get; set; }

    /// <summary>Optional provider folder access. Requires Replace; verified files survive a later failure.</summary>
    public OfficeWorkflowDirectoryOutput? DirectoryOutput { get; set; }

    /// <summary>Document-relative selection such as <c>1-3,last</c>; all pages when omitted.</summary>
    public string? Pages { get; set; }

    /// <summary>Output format.</summary>
    public OfficeImageExportFormat Format { get; set; } = OfficeImageExportFormat.Png;

    /// <summary>Format-specific raster encoding settings, including PNG and lossless WebP effort.</summary>
    public OfficeRasterEncodingOptions RasterEncoding { get; set; } = new();

    /// <summary>Output scale, where 1 is 96 DPI. Defaults to 1.5 (144 DPI). SVG records the scale without rasterizing.</summary>
    public double Scale { get; set; } = 1.5D;

    /// <summary>Optional maximum output width or height in pixels.</summary>
    public int? MaximumDimension { get; set; }

    /// <summary>Maximum selected page count.</summary>
    public int MaximumPages { get; set; } = 100;

    /// <summary>Optional source password.</summary>
    public string? PdfPassword { get; set; }

    /// <summary>How an existing output folder is handled.</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Rename;

    /// <summary>Optional live application ownership check for final publication candidates.</summary>
    public IOfficePublicationGuard? PublicationGuard { get; set; }

    /// <summary>Shared input and aggregate output limits.</summary>
    public OfficeOperationLimits Limits { get; set; } = new();
}

/// <summary>One committed page-image artifact.</summary>
public sealed class PdfPageImageFile {
    internal PdfPageImageFile(
        int pageNumber,
        string path,
        OfficeImageExportFormat format,
        int width,
        int height,
        long sizeBytes) {
        PageNumber = pageNumber;
        Path = path;
        Format = format;
        Width = width;
        Height = height;
        SizeBytes = sizeBytes;
    }

    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }
    /// <summary>Published image path.</summary>
    public string Path { get; }
    /// <summary>Encoded image format.</summary>
    public OfficeImageExportFormat Format { get; }
    /// <summary>Encoded width.</summary>
    public int Width { get; }
    /// <summary>Encoded height.</summary>
    public int Height { get; }
    /// <summary>Encoded byte count.</summary>
    public long SizeBytes { get; }
}

/// <summary>Terminal result of one PDF page-image export.</summary>
public sealed class PdfPageImageExportResult {
    internal PdfPageImageExportResult(
        string requestId,
        OfficeWorkflowStatus status,
        OfficeWorkflowFailureKind failureKind,
        string? outputDirectory,
        long inputBytes,
        long outputBytes,
        TimeSpan duration,
        string summary,
        IReadOnlyList<PdfPageImageFile> files,
        IReadOnlyList<OfficeWorkflowDiagnostic> diagnostics,
        IReadOnlyList<OfficeWorkflowOutputRecovery>? outputRecoveries = null) {
        RequestId = requestId;
        Status = status;
        FailureKind = failureKind;
        OutputDirectory = outputDirectory;
        InputBytes = inputBytes;
        OutputBytes = outputBytes;
        Duration = duration;
        Summary = summary;
        Files = files.ToArray();
        Diagnostics = diagnostics.ToArray();
        OutputRecoveries = outputRecoveries?.ToArray() ?? Array.Empty<OfficeWorkflowOutputRecovery>();
    }

    /// <summary>Caller-provided request identifier.</summary>
    public string RequestId { get; }
    /// <summary>Terminal state.</summary>
    public OfficeWorkflowStatus Status { get; }
    /// <summary>Stable failure category, or <see cref="OfficeWorkflowFailureKind.None"/> when no failure occurred.</summary>
    public OfficeWorkflowFailureKind FailureKind { get; }
    /// <summary>Published output folder.</summary>
    public string? OutputDirectory { get; }
    /// <summary>Source PDF size.</summary>
    public long InputBytes { get; }
    /// <summary>Aggregate encoded image size.</summary>
    public long OutputBytes { get; }
    /// <summary>Total duration.</summary>
    public TimeSpan Duration { get; }
    /// <summary>User-facing outcome.</summary>
    public string Summary { get; }
    /// <summary>Verified published page images, including completed files when a provider batch stops early.</summary>
    public IReadOnlyList<PdfPageImageFile> Files { get; }
    /// <summary>Local copies retained after unconfirmed provider writes or recovery cleanup failures.</summary>
    public IReadOnlyList<OfficeWorkflowOutputRecovery> OutputRecoveries { get; }
    /// <summary>Structured diagnostics.</summary>
    public IReadOnlyList<OfficeWorkflowDiagnostic> Diagnostics { get; }
    /// <summary>Whether export completed successfully.</summary>
    public bool Succeeded => Status == OfficeWorkflowStatus.Completed;
}

/// <summary>Safety and expansion options for heterogeneous PDF assembly.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfAssemblyOptions {
    /// <summary>File suffixes recognized as document bundles by PDF assembly.</summary>
    public static IReadOnlyList<string> ArchiveSuffixes { get; } = Array.AsReadOnly(new[] {
        ".zip", ".7z", ".rar", ".tar", ".tar.gz", ".tgz", ".tar.zst", ".tzst",
        ".tar.xz", ".txz", ".tar.lz", ".tlz", ".tar.lz4", ".tar.bz2"
    });

    /// <summary>Includes nested files when a source is a folder.</summary>
    public bool IncludeSubdirectories { get; set; } = true;

    /// <summary>Ignores unsupported files discovered inside folders and archives.</summary>
    public bool IgnoreDiscoveredUnsupportedFiles { get; set; } = true;

    /// <summary>Maximum normalized source count.</summary>
    public int MaximumSourceCount { get; set; } = 250;

    /// <summary>Maximum aggregate folder files and archive entries inspected before filtering.</summary>
    public int MaximumDiscoveredEntries { get; set; } = 10_000;

    /// <summary>Maximum number of entries inspected in one archive source.</summary>
    public int MaximumArchiveEntries { get; set; } = 1_000;

    /// <summary>Maximum uncompressed byte count for one archive entry.</summary>
    public long MaximumArchiveEntryBytes { get; set; } = 256L * 1024L * 1024L;

    /// <summary>Maximum aggregate uncompressed byte count across all archive sources.</summary>
    public long MaximumArchiveBytes { get; set; } = 512L * 1024L * 1024L;

    /// <summary>Maximum accepted uncompressed-to-compressed ratio for a non-empty member or its shared compression group.</summary>
    public double MaximumArchiveCompressionRatio { get; set; } = 500D;

    /// <summary>Image-to-page settings.</summary>
    public PdfImageImportOptions ImageOptions { get; set; } = new();

    internal PdfAssemblyOptions CloneAndValidate() {
        ArgumentOutOfRangeException.ThrowIfLessThan(MaximumSourceCount, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaximumDiscoveredEntries, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaximumArchiveEntries, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaximumArchiveEntryBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaximumArchiveBytes, 1);
        if (MaximumArchiveCompressionRatio < 1D || double.IsNaN(MaximumArchiveCompressionRatio) || double.IsInfinity(MaximumArchiveCompressionRatio)) {
            throw new ArgumentOutOfRangeException(nameof(MaximumArchiveCompressionRatio));
        }
        if (ImageOptions == null) throw new ArgumentException("Image options cannot be null.", nameof(ImageOptions));
        return new PdfAssemblyOptions {
            IncludeSubdirectories = IncludeSubdirectories,
            IgnoreDiscoveredUnsupportedFiles = IgnoreDiscoveredUnsupportedFiles,
            MaximumSourceCount = MaximumSourceCount,
            MaximumDiscoveredEntries = MaximumDiscoveredEntries,
            MaximumArchiveEntries = MaximumArchiveEntries,
            MaximumArchiveEntryBytes = MaximumArchiveEntryBytes,
            MaximumArchiveBytes = MaximumArchiveBytes,
            MaximumArchiveCompressionRatio = MaximumArchiveCompressionRatio,
            ImageOptions = new PdfImageImportOptions {
                FixedPageSize = ImageOptions.FixedPageSize,
                FallbackPageSize = ImageOptions.FallbackPageSize,
                AutoOrientPage = ImageOptions.AutoOrientPage,
                Margin = ImageOptions.Margin,
                Fit = ImageOptions.Fit,
                MaximumPageDimension = ImageOptions.MaximumPageDimension
            }
        };
    }
}

/// <summary>Request to assemble PDFs, images, Office documents, folders, and supported archive bundles into one PDF.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfAssemblyRequest {
    /// <summary>Caller-provided request identifier.</summary>
    public string Id { get; set; } = Guid.NewGuid().ToString("N");

    /// <summary>Ordered files, folders, or supported archive bundles.</summary>
    public required IReadOnlyList<string> Sources { get; set; }

    /// <summary>Optional provider streams keyed by their original entries in <see cref="Sources"/>.</summary>
    public IReadOnlyDictionary<string, OfficeWorkflowStreamInput> SourceStreams { get; set; } = new Dictionary<string, OfficeWorkflowStreamInput>();

    /// <summary>Optional provider folders keyed by their original entries in <see cref="Sources"/>. Relative resources are staged together and verified before publication.</summary>
    public IReadOnlyDictionary<string, OfficeWorkflowDirectoryInput> SourceDirectories { get; set; } = new Dictionary<string, OfficeWorkflowDirectoryInput>();

    /// <summary>Requested output PDF.</summary>
    public required string OutputPath { get; set; }

    /// <summary>Optional verified direct-write access for the selected PDF provider destination.</summary>
    public OfficeWorkflowStreamOutput? OutputStream { get; set; }

    /// <summary>How an existing output path is handled.</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Rename;

    /// <summary>Optional live application ownership check for final publication candidates.</summary>
    public IOfficePublicationGuard? PublicationGuard { get; set; }

    /// <summary>Output intent used while normalizing Office inputs.</summary>
    public OfficeConversionProfile OutputProfile { get; set; } = OfficeConversionProfile.Faithful;

    /// <summary>Optional password used for source PDFs.</summary>
    public string? PdfPassword { get; set; }

    /// <summary>Expansion and intake controls.</summary>
    public PdfAssemblyOptions Options { get; set; } = new();

    /// <summary>Shared input and final output limits.</summary>
    public OfficeOperationLimits Limits { get; set; } = new();
}

/// <summary>Terminal result of one heterogeneous PDF assembly.</summary>
public sealed class PdfAssemblyResult {
    internal PdfAssemblyResult(
        string requestId,
        OfficeWorkflowStatus status,
        OfficeWorkflowFailureKind failureKind,
        string? outputPath,
        int sourceCount,
        int pageCount,
        long inputBytes,
        long outputBytes,
        TimeSpan duration,
        string summary,
        IReadOnlyList<OfficeWorkflowDiagnostic> diagnostics,
        OfficeWorkflowOutputRecovery? recovery = null) {
        RequestId = requestId;
        Status = status;
        FailureKind = failureKind;
        OutputPath = outputPath;
        SourceCount = sourceCount;
        PageCount = pageCount;
        InputBytes = inputBytes;
        OutputBytes = outputBytes;
        Duration = duration;
        Summary = summary;
        Diagnostics = diagnostics.ToArray();

        Recovery = recovery;
    }

    /// <summary>Caller-provided request identifier.</summary>
    public string RequestId { get; }
    /// <summary>Terminal state.</summary>
    public OfficeWorkflowStatus Status { get; }
    /// <summary>Stable failure category, or <see cref="OfficeWorkflowFailureKind.None"/> when no failure occurred.</summary>
    public OfficeWorkflowFailureKind FailureKind { get; }
    /// <summary>Published PDF path.</summary>
    public string? OutputPath { get; }
    /// <summary>Gets a retained local artifact when provider publication or recovery cleanup needs attention.</summary>
    public OfficeWorkflowOutputRecovery? Recovery { get; }
    /// <summary>Normalized source count.</summary>
    public int SourceCount { get; }
    /// <summary>Output page count.</summary>
    public int PageCount { get; }
    /// <summary>Aggregate normalized source bytes.</summary>
    public long InputBytes { get; }
    /// <summary>Published PDF byte count.</summary>
    public long OutputBytes { get; }
    /// <summary>Total duration.</summary>
    public TimeSpan Duration { get; }
    /// <summary>User-facing outcome.</summary>
    public string Summary { get; }
    /// <summary>Structured diagnostics.</summary>
    public IReadOnlyList<OfficeWorkflowDiagnostic> Diagnostics { get; }
    /// <summary>Whether assembly completed successfully.</summary>
    public bool Succeeded => Status == OfficeWorkflowStatus.Completed;
}
