using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Markdown;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Creates native Markdown HTML document, styling and resource-link settings.</summary>
/// <example>
///   <summary>Convert Markdown to a standalone HTML page.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Convert-OfficeDocument -Path .\README.md -To Html -OutputPath .\README.html -Options (New-OfficeMarkdownHtmlOptions -Shell Document)</code>
///   <para>Renders README.md as a complete HTML document with head and styles.</para>
/// </example>
/// <example>
///   <summary>Build an offline documentation site.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$html = New-OfficeMarkdownHtmlOptions -Shell Document -Style GithubAuto -AssetMode Offline -IncludeAnchorLinks -ExternalLinksTargetBlank
/// Get-ChildItem .\Docs -Filter *.md | Convert-OfficeDocument -To Html -OutputDirectory .\Site -Options $html</code>
///   <para>Converts every page in the Docs folder to self-contained HTML with inline CSS, heading anchors and external links opening in a new tab.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeMarkdownHtmlOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(MarkdownHtmlExportOptions))]
public sealed class NewOfficeMarkdownHtmlOptionsCommand : OfficeCmdlet {
    /// <summary>Native syntax, normalization, URL and input-limit policy, captured independently.</summary>
    [Parameter(ParameterSetName = "Default"), OfficeOptionsTransformation(typeof(MarkdownLoadOptions))]
    public MarkdownLoadOptions? LoadOptions { get; set; }
    /// <summary>Built-in theme, shared theme object or theme template.</summary>
    [Parameter(ParameterSetName = "Default"), OfficeThemeTransformation]
    public OfficeThemeInput? Theme { get; set; }
    /// <summary>Write a Fragment for a host page, the default, or a complete Document.</summary>
    [Parameter]
    public OfficeHtmlShell Shell { get; set; }
    /// <summary>Native Style setting.</summary>
    [Parameter]
    public OfficeHtmlStyle? Style { get; set; }
    /// <summary>How the built-in styles reach the page: Inline, the default, ExternalFile, Link with -StylesheetHref, or None.</summary>
    [Parameter]
    public OfficeHtmlStyleDelivery DefaultStyles { get; set; }
    /// <summary>Address of your own stylesheet, used with -DefaultStyles Link.</summary>
    [Parameter]
    public string? StylesheetHref { get; set; }
    /// <summary>Native AssetMode setting.</summary>
    [Parameter]
    public MarkdownAssetMode? AssetMode { get; set; }
    /// <summary>Page title; the first level-one heading is used when omitted.</summary>
    [Parameter]
    public string? Title { get; set; }
    /// <summary>Native RawHtmlHandling setting.</summary>
    [Parameter]
    public MarkdownRawHtmlHandling? RawHtmlHandling { get; set; }
    /// <summary>Native ExternalLinksRel setting.</summary>
    [Parameter]
    public string? ExternalLinksRel { get; set; }
    /// <summary>Native ExternalLinksReferrerPolicy setting.</summary>
    [Parameter]
    public string? ExternalLinksReferrerPolicy { get; set; }
    /// <summary>Native ImagesReferrerPolicy setting.</summary>
    [Parameter]
    public string? ImagesReferrerPolicy { get; set; }
    /// <summary>Enable or explicitly disable IncludeAnchorLinks.</summary>
    [Parameter]
    public SwitchParameter IncludeAnchorLinks { get; set; }
    /// <summary>Enable or explicitly disable GitHubTaskListHtml.</summary>
    [Parameter]
    public SwitchParameter GitHubTaskListHtml { get; set; }
    /// <summary>Enable or explicitly disable GitHubFootnoteHtml.</summary>
    [Parameter]
    public SwitchParameter GitHubFootnoteHtml { get; set; }
    /// <summary>Enable or explicitly disable ExternalLinksTargetBlank.</summary>
    [Parameter]
    public SwitchParameter ExternalLinksTargetBlank { get; set; }
    /// <summary>Enable or explicitly disable RestrictHttpLinksToBaseOrigin.</summary>
    [Parameter]
    public SwitchParameter RestrictHttpLinksToBaseOrigin { get; set; }
    /// <summary>Enable or explicitly disable RestrictHttpImagesToBaseOrigin.</summary>
    [Parameter]
    public SwitchParameter RestrictHttpImagesToBaseOrigin { get; set; }
    /// <summary>Enable or explicitly disable BlockExternalHttpImages.</summary>
    [Parameter]
    public SwitchParameter BlockExternalHttpImages { get; set; }
    /// <summary>Enable or explicitly disable ImagesLoadingLazy.</summary>
    [Parameter]
    public SwitchParameter ImagesLoadingLazy { get; set; }
    /// <summary>Enable or explicitly disable ImagesDecodingAsync.</summary>
    [Parameter]
    public SwitchParameter ImagesDecodingAsync { get; set; }
    /// <summary>Additional allowed HTTP hosts.</summary>
    [Parameter]
    public string[]? AllowedHttpLinkHost { get; set; }
    /// <summary>Additional allowed HTTP hosts.</summary>
    [Parameter]
    public string[]? AllowedHttpImageHost { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new MarkdownHtmlExportOptions();
        if (LoadOptions != null) options.ReaderOptions = LoadOptions.Clone();
        if (Theme != null) options.Theme = MarkdownVisualTheme.FromOfficeTheme(Theme.Resolve(OfficeTheme.FromDocument));
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Shell))) options.DocumentOutput.Shell = Shell;
        if (Style.HasValue) options.Style = Style.Value;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(DefaultStyles))) options.DocumentOutput.DefaultStyles = DefaultStyles;
        if (StylesheetHref != null) options.DocumentOutput.StylesheetHref = StylesheetHref;
        if (AssetMode.HasValue) options.AssetMode = AssetMode.Value;
        if (Title != null) options.DocumentOutput.Title = Title;
        if (RawHtmlHandling.HasValue) options.RawHtmlHandling = RawHtmlHandling.Value;
        if (ExternalLinksRel != null) options.ExternalLinksRel = ExternalLinksRel;
        if (ExternalLinksReferrerPolicy != null) options.ExternalLinksReferrerPolicy = ExternalLinksReferrerPolicy;
        if (ImagesReferrerPolicy != null) options.ImagesReferrerPolicy = ImagesReferrerPolicy;
        if (BoundSwitch(nameof(IncludeAnchorLinks)) is bool includeAnchorLinks) options.IncludeAnchorLinks = includeAnchorLinks;
        if (BoundSwitch(nameof(GitHubTaskListHtml)) is bool gitHubTaskListHtml) options.GitHubTaskListHtml = gitHubTaskListHtml;
        if (BoundSwitch(nameof(GitHubFootnoteHtml)) is bool gitHubFootnoteHtml) options.GitHubFootnoteHtml = gitHubFootnoteHtml;
        if (BoundSwitch(nameof(ExternalLinksTargetBlank)) is bool externalLinksTargetBlank) options.ExternalLinksTargetBlank = externalLinksTargetBlank;
        if (BoundSwitch(nameof(RestrictHttpLinksToBaseOrigin)) is bool restrictHttpLinksToBaseOrigin) options.RestrictHttpLinksToBaseOrigin = restrictHttpLinksToBaseOrigin;
        if (BoundSwitch(nameof(RestrictHttpImagesToBaseOrigin)) is bool restrictHttpImagesToBaseOrigin) options.RestrictHttpImagesToBaseOrigin = restrictHttpImagesToBaseOrigin;
        if (BoundSwitch(nameof(BlockExternalHttpImages)) is bool blockExternalHttpImages) options.BlockExternalHttpImages = blockExternalHttpImages;
        if (BoundSwitch(nameof(ImagesLoadingLazy)) is bool imagesLoadingLazy) options.ImagesLoadingLazy = imagesLoadingLazy;
        if (BoundSwitch(nameof(ImagesDecodingAsync)) is bool imagesDecodingAsync) options.ImagesDecodingAsync = imagesDecodingAsync;
        if (AllowedHttpLinkHost != null) foreach (var item in AllowedHttpLinkHost) options.AllowedHttpLinkHosts.Add(item);
        if (AllowedHttpImageHost != null) foreach (var item in AllowedHttpImageHost) options.AllowedHttpImageHosts.Add(item);
        WriteObject(options);
    }
}
