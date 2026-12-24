using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Writes a smaller or sanitized copy of a PDF.</summary>
/// <example><summary>Write a smaller copy of a report.</summary><code>Optimize-OfficePdf -Path .\Reports\Annual-Report.pdf -OutputPath .\Reports\Annual-Report-Small.pdf</code></example>
/// <example><summary>Fit a scanned contract into an upload limit.</summary><code>Optimize-OfficePdf -Path .\Contracts\Scan.pdf -OutputPath .\Contracts\Scan-Small.pdf -TargetSize 1MB</code></example>
/// <example>
///   <summary>Shrink an archive folder.</summary>
///   <code>$null = New-Item -Path .\Archive\Optimized -ItemType Directory -Force
/// Get-ChildItem -Path .\Archive -Filter '*.pdf' | ForEach-Object {
///     $output = Join-Path -Path .\Archive\Optimized -ChildPath $_.Name
///     $null = Optimize-OfficePdf -LiteralPath $_.FullName -OutputPath $output -NoClobber
///     [pscustomobject]@{
///         File     = $_.Name
///         BeforeKB = [math]::Round($_.Length / 1KB)
///         AfterKB  = [math]::Round((Get-Item -LiteralPath $output).Length / 1KB)
///     }
/// }</code>
///   <para>Optimizes every PDF in a folder into a separate output folder and lists the savings per file.</para>
/// </example>
[Cmdlet("Optimize", "OfficePdf", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(object))]
public sealed class OptimizeOfficePdfCommand : OfficeCmdlet {
    private readonly List<string> _inputs = new();
    /// <summary>PDF paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "PathDirectory", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "PathSanitize", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "PathSanitizeDirectory", Mandatory = true, Position = 0)]
    public string[]? Path { get; set; }
    /// <summary>Destination file for a single input.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true)]
    [Parameter(ParameterSetName = "PathSanitize", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPathSanitize", Mandatory = true)]
    public string? OutputPath { get; set; }
    /// <summary>Best quality kept for photos and scans. Original, the default, loses nothing; High, Medium and Low lower the resolution and store images as JPEG.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    public PdfImageQuality ImageQuality { get; set; }
    /// <summary>Largest acceptable output in bytes, such as 1MB. Images lose only as much quality as needed; a warning tells when the size cannot be reached.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [ValidateRange(1L, long.MaxValue)]
    public long? TargetSize { get; set; }
    /// <summary>Leave uncompressed streams uncompressed.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    public SwitchParameter NoCompressStream { get; set; }
    /// <summary>Keep objects nothing in the document refers to.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    public SwitchParameter KeepUnreferencedObject { get; set; }
    /// <summary>Keep identical streams instead of storing them once.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    public SwitchParameter KeepDuplicateStream { get; set; }
    /// <summary>Write the optimized file even when it is not smaller than the input.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    public SwitchParameter AllowLarger { get; set; }
    /// <summary>Smallest stream, in bytes, worth compressing; 128 by default.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    public int? MinimumStreamCompressionSize { get; set; }
    /// <summary>Argument transformation also accepts a plain string (with a warning) or a PSCredential (its password).</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "PathSanitize")]
    [Parameter(ParameterSetName = "PathSanitizeDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "LiteralPathSanitize")]
    [Parameter(ParameterSetName = "LiteralPathSanitizeDirectory")]
    [OfficePasswordTransformation]
    public System.Security.SecureString? Password { get; set; }
    /// <summary>After successful authentication only; never bypasses a missing password.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "PathSanitize")]
    [Parameter(ParameterSetName = "PathSanitizeDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "LiteralPathSanitize")]
    [Parameter(ParameterSetName = "LiteralPathSanitizeDirectory")]
    public SwitchParameter IgnorePermissionRestrictions { get; set; }
    /// <summary>Native source parsing, authentication and resource settings.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "PathSanitize")]
    [Parameter(ParameterSetName = "PathSanitizeDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "LiteralPathSanitize")]
    [Parameter(ParameterSetName = "LiteralPathSanitizeDirectory")]
    [OfficeOptionsTransformation(typeof(PdfLoadOptions))]
    public PdfLoadOptions? LoadOptions { get; set; }
    /// <summary>Refuse to replace an existing output file.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "PathSanitize")]
    [Parameter(ParameterSetName = "PathSanitizeDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "LiteralPathSanitize")]
    [Parameter(ParameterSetName = "LiteralPathSanitizeDirectory")]
    public SwitchParameter NoClobber { get; set; }
    /// <summary>Return the optimization report, or the hidden-data result with -Sanitize, instead of the written FileInfo.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "PathSanitize")]
    [Parameter(ParameterSetName = "PathSanitizeDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "LiteralPathSanitize")]
    [Parameter(ParameterSetName = "LiteralPathSanitizeDirectory")]
    public SwitchParameter PassThru { get; set; }
    /// <summary>Destination folder; each output keeps its input file name.</summary>
    [Parameter(ParameterSetName = "PathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "PathSanitizeDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPathSanitizeDirectory", Mandatory = true)]
    public string? OutputDirectory { get; set; }
    /// <summary>Also remove hidden data. By default this removes attachments and active content; add DocumentProperties through -HiddenDataOptions to remove metadata too.</summary>
    [Parameter(ParameterSetName = "PathSanitize", Mandatory = true)]
    [Parameter(ParameterSetName = "PathSanitizeDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPathSanitize", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPathSanitizeDirectory", Mandatory = true)]
    public SwitchParameter Sanitize { get; set; }
    /// <summary>Hidden-data categories that -Sanitize removes, from New-OfficeHiddenDataOptions or a hashtable such as @{ Kinds = 'ActiveContent, Attachments, DocumentProperties' }. Defaults to attachments and active content: scripts, unsafe actions and links, and rich media.</summary>
    [Parameter(ParameterSetName = "PathSanitize")]
    [Parameter(ParameterSetName = "PathSanitizeDirectory")]
    [Parameter(ParameterSetName = "LiteralPathSanitize")]
    [Parameter(ParameterSetName = "LiteralPathSanitizeDirectory")]
    [OfficeOptionsTransformation(typeof(OfficeHiddenDataOptions))]
    public OfficeHiddenDataOptions? HiddenDataOptions { get; set; }
    /// <summary>Literal PDF paths, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "LiteralPathDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "LiteralPathSanitize", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "LiteralPathSanitizeDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[]? LiteralPath { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        _inputs.AddRange(OfficePath.ResolveInputs(this, LiteralPath ?? Path ?? Array.Empty<string>(), LiteralPath != null));
    }

    /// <inheritdoc />
    protected override void EndProcessing() {
        foreach (var pair in PdfFileCommandInputs.Resolve(this, null, _inputs.ToArray(), OutputPath, OutputDirectory, NoClobber)) {
            if (!ShouldProcess(pair.Output, "Optimize PDF")) continue;
            using var document = PdfDocument.Load(pair.Input, PdfCommandUtilities.CreateReadOptions(LoadOptions, Password, IgnorePermissionRestrictions));
            if (Sanitize) {
                var result = document.RemoveHiddenData(HiddenDataOptions ?? new OfficeHiddenDataOptions {
                    Kinds = OfficeHiddenDataKinds.ActiveContent | OfficeHiddenDataKinds.Attachments
                });
                PdfCommandUtilities.EnsureDirectory(pair.Output);
                OfficeFile.Write(pair.Output, stream => { byte[] bytes = result.ToBytes(); stream.Write(bytes, 0, bytes.Length); }, NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace);
                WriteObject(PassThru ? (object)result : new FileInfo(pair.Output));
            } else {
                var result = document.Optimization.Apply(new PdfOptimizationOptions {
                    ImageQuality = ImageQuality,
                    TargetSizeBytes = TargetSize,
                    CompressUnfilteredStreams = !NoCompressStream,
                    RemoveUnreferencedObjects = !KeepUnreferencedObject,
                    DeduplicateIdenticalStreams = !KeepDuplicateStream,
                    KeepOriginalWhenNotSmaller = !AllowLarger,
                    MinStreamCompressionBytes = MinimumStreamCompressionSize ?? 128
                });
                if (result.TargetSizeReached == false)
                    WriteWarning($"{pair.Output}: the smallest readable result has {result.OptimizedLengthBytes} bytes, more than the {TargetSize} bytes requested.");
                PdfCommandUtilities.EnsureDirectory(pair.Output);
                document.Save(pair.Output, new PdfSaveOptions { FileConflict = NoClobber
                    ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace });
                WriteObject(PassThru ? (object)result : new FileInfo(pair.Output));
            }
        }
    }
}
