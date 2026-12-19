using System.Management.Automation;
using OfficeIMO.Epub;
using PSWriteOffice.Services;
using PSWriteOffice.Foundation;
using OfficeIMO;

namespace PSWriteOffice.Cmdlets.Epub;

/// <summary>Adds an image, font, stylesheet or media payload without executing it.</summary>
/// <example>
///   <summary>Adds an image, font, stylesheet or media payload without executing it.</summary>
///   <code>$book | Add-OfficeEpubResource -Path ./cover.png -Id cover -MediaType image/png</code>
/// </example>
/// <example>
///   <summary>Ship a stylesheet and a font.</summary>
///   <code>New-OfficeEpub -Path .\Out\Brand-Guide.epub -Title 'Brand guide' {
///     EpubResource -Path .\Book\styles\book.css -Id css -MediaType text/css -ContainerPath 'Styles/book.css'
///     EpubResource -Path .\Book\fonts\Inter.woff2 -Id inter -MediaType font/woff2 -ContainerPath 'Fonts/Inter.woff2'
///     EpubChapter 'Typography' -Markdown (Get-Content -Path .\Book\typography.md -Raw)
/// }</code>
///   <para>Adds the house stylesheet and font so chapters can reference them.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeEpubResource", DefaultParameterSetName = "Default")]
[OutputType(typeof(EpubManifestItem))]
[Alias("EpubResource") ]
public sealed class AddOfficeEpubResourceCommand : OfficeDocumentCmdlet<EpubPublication> {
    /// <summary>Literal payload path.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Default")]
    public string Path { get; set; } = string.Empty;

    /// <summary>Unique manifest identifier.</summary>
    [Parameter(Mandatory = true)]
    public string Id { get; set; } = string.Empty;

    /// <summary>Explicit MIME type.</summary>
    [Parameter(Mandatory = true)]
    public string MediaType { get; set; } = string.Empty;

    /// <summary>Optional package-relative path; omission uses EPUB/assets and the source filename.</summary>
    [Parameter]
    public string? ContainerPath { get; set; }

    /// <summary>Maximum input payload bytes.</summary>
    [Parameter]
    [ValidateRange(1L, int.MaxValue)]
    public long MaxInputBytes { get; set; } = 33554432;

    /// <summary>Return the created or changed object.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        EpubPublication publication = GetDocument();
        var path = OfficeFileCommandUtilities.ResolvePath(this, Path);
        long length = new FileInfo(path).Length;
        if (length > MaxInputBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, nameof(MaxInputBytes), MaxInputBytes, length, "The resource exceeds MaxInputBytes.");
        byte[] payload = File.ReadAllBytes(path);
        var resource = publication.AddResource(Id, ContainerPath ?? "EPUB/assets/" + System.IO.Path.GetFileName(path), MediaType, payload);
        if (PassThru.IsPresent) WriteObject(resource);
    }
}
