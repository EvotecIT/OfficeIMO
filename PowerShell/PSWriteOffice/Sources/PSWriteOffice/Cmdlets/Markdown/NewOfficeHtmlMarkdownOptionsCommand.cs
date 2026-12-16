using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Creates native HTML-to-Markdown import and writer settings without converting or writing files.</summary>
/// <example><summary>Convert HTML using a portable Markdown profile.</summary>
/// <code>$options = New-OfficeHtmlMarkdownOptions -Portable -LineEnding LF
/// Convert-OfficeDocument -Path ./Report.html -To Markdown -OutputPath ./Report.md -Options $options</code></example>
/// <example>
///   <summary>Migrate an exported wiki to Markdown.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeHtmlMarkdownOptions -BaseUri 'https://wiki.example.com/' -ImageExportMode Files -ImageDirectory .\Wiki\images -UnknownInlineHandling Bypass
/// Get-ChildItem .\Export -Filter *.html | Convert-OfficeDocument -To Markdown -OutputDirectory .\Wiki -Options $options</code>
///   <para>Resolves relative links against the old wiki address, saves embedded images as files and drops inline HTML that Markdown cannot express.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeHtmlMarkdownOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(HtmlMarkdownExportOptions))]
public sealed class NewOfficeHtmlMarkdownOptionsCommand : OfficeCmdlet, IMarkdownWriteOptionSource {
    /// <summary>Native settings to copy before applying explicit changes.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Default"), OfficeOptionsTransformation(typeof(HtmlMarkdownExportOptions)), ValidateNotNull]
    public HtmlMarkdownExportOptions? BaseOptions { get; set; }
    /// <summary>Start with the native portable profile instead of the OfficeIMO profile.</summary>
    [Parameter]
    public SwitchParameter Portable { get; set; }
    /// <summary>Absolute base URI for relative links and images.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? BaseUri { get; set; }
    /// <summary>Include the complete HTML document instead of only its body.</summary>
    [Parameter]
    public SwitchParameter IncludeDocumentChrome { get; set; }
    /// <summary>Retain script and style elements in the generated Markdown.</summary>
    [Parameter]
    public SwitchParameter PreserveScriptsAndStyles { get; set; }
    /// <summary>Block elements without a Markdown form: Preserve their HTML, the default, Drop them, Bypass to keep only their content, or Raise an error.</summary>
    [Parameter]
    public MarkdownHtmlUnknownTagHandling? UnknownBlockHandling { get; set; }
    /// <summary>Inline elements without a Markdown form: Preserve their HTML, the default, Drop them, Bypass to keep only their content, or Raise an error.</summary>
    [Parameter]
    public MarkdownHtmlUnknownTagHandling? UnknownInlineHandling { get; set; }
    /// <summary>Maximum accepted HTML input characters; null removes a copied limit.</summary>
    [Parameter]
    public int? MaxInputCharacters { get; set; }
    /// <summary>What to do with data URI images: keep them Embedded, the default, write Files to -ImageDirectory, or None to drop them.</summary>
    [Parameter]
    public OfficeImageExportMode? ImageExportMode { get; set; }
    /// <summary>Literal directory for image files; creating options does not create it.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? ImageDirectory { get; set; }
    /// <summary>Preserve or suppress repeated listing-card metadata.</summary>
    [Parameter]
    public MarkdownHtmlListingCardMetadataMode? ListingCardMetadataMode { get; set; }
    /// <summary>Maximum columns after expanding HTML table spans.</summary>
    [Parameter, ValidateRange(1, 4096)]
    public int? MaxTableExpandedColumns { get; set; }
    /// <summary>Native Markdown writer settings to copy.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(MarkdownSaveOptions)), ValidateNotNull]
    public MarkdownSaveOptions? SaveOptions { get; set; }
    /// <summary>Start with a named Markdown writer profile.</summary>
    [Parameter]
    public MarkdownOutputProfile? WriteProfile { get; set; }
    /// <summary>How the Markdown writer serializes images.</summary>
    [Parameter]
    public MarkdownImageRenderingMode? ImageRenderingMode { get; set; }
    /// <summary>Output line endings.</summary>
    [Parameter]
    public OfficeLineEnding? LineEnding { get; set; }
    /// <summary>Unordered list marker.</summary>
    [Parameter, ValidateSet("-", "*", "+")]
    public string? UnorderedListMarker { get; set; }
    string? IMarkdownWriteOptionSource.LineEnding => LineEnding?.ToString();

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (BaseOptions != null && Portable) throw new PSArgumentException("Choose BaseOptions or Portable.");
        if (MaxInputCharacters is <= 0) throw new PSArgumentException("MaxInputCharacters must be positive or null.");
        HtmlMarkdownExportOptions options = BaseOptions?.Clone() ?? (Portable
            ? HtmlMarkdownExportOptions.CreatePortableProfile() : HtmlMarkdownExportOptions.CreateOfficeIMOProfile());
        if (BoundSwitch(nameof(IncludeDocumentChrome)) is bool chrome) options.BodyContentsOnly = !chrome;
        if (BoundSwitch(nameof(PreserveScriptsAndStyles)) is bool scripts) options.RemoveScriptsAndStyles = !scripts;
        if (UnknownBlockHandling.HasValue) options.UnknownBlockHandling = UnknownBlockHandling.Value;
        if (UnknownInlineHandling.HasValue) options.UnknownInlineHandling = UnknownInlineHandling.Value;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MaxInputCharacters))) options.MaxInputCharacters = MaxInputCharacters;
        if (BaseUri != null) options.BaseUri = new Uri(BaseUri, UriKind.Absolute);
        if (ImageExportMode.HasValue) options.ImageExportMode = ImageExportMode.Value;
        if (ImageDirectory != null) options.ImageDirectory = ResolveOutputDirectory(ImageDirectory);
        if (ListingCardMetadataMode.HasValue) options.ListingCardMetadataMode = ListingCardMetadataMode.Value;
        if (MaxTableExpandedColumns.HasValue) options.MaxTableExpandedColumns = MaxTableExpandedColumns.Value;
        MarkdownSaveOptions? writer = MarkdownOptionUtilities.BuildWriteOptions(this, options.Output);
        if (writer != null) options.Output = writer;
        WriteObject(options);
    }
}
