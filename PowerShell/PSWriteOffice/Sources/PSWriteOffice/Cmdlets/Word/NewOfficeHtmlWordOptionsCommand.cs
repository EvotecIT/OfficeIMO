using System.Management.Automation;
using OfficeIMO.Word.Html;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Creates native HTML-to-Word options for Convert-OfficeDocument.</summary>
/// <example><summary>Apply an explicit stylesheet while keeping document-linked stylesheets disabled.</summary>
/// <code>$options = New-OfficeHtmlWordOptions -StylesheetPath ./report.css -PreformattedTextAsTable
/// Convert-OfficeDocument -Path ./Report.html -To Word -OutputPath ./Report.docx -Options $options</code></example>
/// <example>
///   <summary>Turn intranet pages into Word documents.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeHtmlWordOptions -BasePath .\Site -StylesheetPath .\Site\css\brand.css -IncludeListStyles -ContinueNumbering
/// Get-ChildItem -Path .\Site\Policies -Filter *.html |
///     Convert-OfficeDocument -To Word -OutputDirectory .\Docs\Policies -Options $options</code>
///   <para>Applies the site stylesheet, resolves relative images from the site folder and keeps list numbering across lists.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeHtmlWordOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(HtmlWordExportOptions))]
public sealed class NewOfficeHtmlWordOptionsCommand : OfficeCmdlet {
    /// <summary>Font family for imported text.</summary>
    [Parameter(ParameterSetName = "Default"), ValidateNotNullOrEmpty]
    public string? Font { get; set; }
    /// <summary>Filesystem base folder for relative resources, without creating it.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? BasePath { get; set; }
    /// <summary>Explicit literal stylesheet files, resolved through the FileSystem provider.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string[]? StylesheetPath { get; set; }
    /// <summary>Additional CSS stylesheet text.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string[]? StylesheetContent { get; set; }
    /// <summary>Import list style information.</summary>
    [Parameter]
    public SwitchParameter IncludeListStyles { get; set; }
    /// <summary>Continue numbering across imported lists.</summary>
    [Parameter]
    public SwitchParameter ContinueNumbering { get; set; }
    /// <summary>Allow heading numbering during import.</summary>
    [Parameter]
    public SwitchParameter SupportsHeadingNumbering { get; set; }
    /// <summary>Place preformatted blocks in a single-cell table.</summary>
    [Parameter]
    public SwitchParameter PreformattedTextAsTable { get; set; }
    /// <summary>Position of an imported table caption.</summary>
    [Parameter]
    public WordHtmlTableCaptionPosition TableCaptionPosition { get; set; }
    /// <summary>How HTML section tags map into Word.</summary>
    [Parameter]
    public WordHtmlSectionTagHandling SectionTagHandling { get; set; }
    /// <summary>Paragraph style, by identifier or name, for generated body paragraphs without another style.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? DefaultParagraphStyle { get; set; }
    /// <summary>Map CSS classes to the document's paragraph styles and keep paragraph styles inside block quotes.</summary>
    [Parameter]
    public SwitchParameter PreferDocumentStyles { get; set; }
    /// <summary>Ignore CSS and -Font formatting so the document's styles decide how text looks.</summary>
    [Parameter]
    public SwitchParameter IgnoreCssFormatting { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new HtmlWordExportOptions();
        if (Font != null) options.FontFamily = Font;
        if (BasePath != null) options.BasePath = ResolveOutputDirectory(BasePath);
        foreach (string path in StylesheetPath ?? Array.Empty<string>()) {
            foreach (string resolved in OfficePath.ResolveInput(SessionState, path, literal: true)) options.StylesheetPaths.Add(resolved);
        }
        foreach (string content in StylesheetContent ?? Array.Empty<string>()) options.StylesheetContents.Add(content);
        if (BoundSwitch(nameof(IncludeListStyles)) is bool lists) options.IncludeListStyles = lists;
        if (BoundSwitch(nameof(ContinueNumbering)) is bool numbering) options.ContinueNumbering = numbering;
        if (BoundSwitch(nameof(SupportsHeadingNumbering)) is bool headings) options.SupportsHeadingNumbering = headings;
        if (BoundSwitch(nameof(PreformattedTextAsTable)) is bool pre) options.PreformattedTextAsTable = pre;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(TableCaptionPosition))) options.TableCaptionPosition = TableCaptionPosition;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(SectionTagHandling))) options.SectionTagHandling = SectionTagHandling;
        if (DefaultParagraphStyle != null) options.DefaultParagraphStyleId = DefaultParagraphStyle;
        if (BoundSwitch(nameof(PreferDocumentStyles)) is bool documentStyles) options.PreferDocumentStyles = documentStyles;
        if (BoundSwitch(nameof(IgnoreCssFormatting)) is bool ignoreCss) options.IgnoreCssFormatting = ignoreCss;
        WriteObject(options);
    }
}
