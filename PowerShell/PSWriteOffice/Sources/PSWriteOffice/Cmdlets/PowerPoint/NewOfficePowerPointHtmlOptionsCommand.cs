using System.Management.Automation;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO;
using OfficeIMO.PowerPoint.Html;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Creates native PowerPoint-to-HTML settings for Convert-OfficeDocument.</summary>
/// <example><summary>Publish a deck with the Modern document theme.</summary>
/// <code>$options = New-OfficePowerPointHtmlOptions -Theme Modern -NoNotes
/// Convert-OfficeDocument -Path ./Review.pptx -To Html -OutputPath ./Review.html -Options $options</code></example>
/// <example><summary>Export a visual review without inventories or extraction proof.</summary>
/// <code>$options = New-OfficePowerPointHtmlOptions -Profile VisualReview -NoMasterInventory -NoExtractionProof
/// Convert-OfficeDocument -Path ./Review.pptx -To Html -OutputPath ./Review.visual.html -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficePowerPointHtmlOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(PowerPointHtmlExportOptions))]
public sealed class NewOfficePowerPointHtmlOptionsCommand : OfficeCmdlet {
    /// <summary>Semantic slide content or positioned visual review.</summary>
    [Parameter(ParameterSetName = "Default")]
    public PowerPointHtmlExportProfile Profile { get; set; } = PowerPointHtmlExportProfile.SemanticSlides;

    /// <summary>Optional theme whose colors and fonts the built-in styles use.</summary>
    [Parameter, OfficeThemeTransformation]
    public OfficeThemeInput? Theme { get; set; }

    /// <summary>Optional HTML document title.</summary>
    [Parameter]
    public string? Title { get; set; }

    /// <summary>Include slides marked hidden.</summary>
    [Parameter]
    public SwitchParameter IncludeHiddenSlides { get; set; }

    /// <summary>Omit speaker notes.</summary>
    [Parameter]
    public SwitchParameter NoNotes { get; set; }

    /// <summary>Omit table content.</summary>
    [Parameter]
    public SwitchParameter NoTables { get; set; }

    /// <summary>Include shapes marked hidden.</summary>
    [Parameter]
    public SwitchParameter IncludeHiddenShapes { get; set; }

    /// <summary>Omit slide-aligned extraction proof.</summary>
    [Parameter]
    public SwitchParameter NoExtractionProof { get; set; }

    /// <summary>Omit the master, layout and theme inventory.</summary>
    [Parameter]
    public SwitchParameter NoMasterInventory { get; set; }

    /// <summary>Whether the page starts with a visible heading. Include is the default; Omit keeps the HTML title.</summary>
    [Parameter]
    public OfficeHeadingMode Heading { get; set; }

    /// <summary>Whether each slide starts with a heading such as "Slide 1". Include is the default.</summary>
    [Parameter]
    public OfficeHeadingMode SlideHeadings { get; set; }

    /// <summary>Omit visible visual-review render diagnostics.</summary>
    [Parameter]
    public SwitchParameter NoRenderDiagnostics { get; set; }

    /// <summary>Layout style of the built-in stylesheet; WordLike is the default.</summary>
    [Parameter]
    public OfficeVisualThemeKind Style { get; set; }

    /// <summary>A complete HTML document, the default, or a fragment to place in another page.</summary>
    [Parameter]
    public OfficeHtmlShell Shell { get; set; }

    /// <summary>How the built-in styles reach the page: Inline, the default; Link with -StylesheetHref; or None. ExternalFile writes them to a .css file named after the HTML file and needs a save straight to a path, so Convert-OfficeDocument rejects it.</summary>
    [Parameter]
    public OfficeHtmlStyleDelivery DefaultStyles { get; set; }

    /// <summary>Address of your own stylesheet, used with -DefaultStyles Link.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? StylesheetHref { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new PowerPointHtmlExportOptions {
            ExportProfile = Profile,
            IncludeNotes = FeatureEnabled("Notes"),
            IncludeTables = FeatureEnabled("Tables"),
            IncludeExtractionProof = FeatureEnabled("ExtractionProof"),
            IncludeMasterInventory = FeatureEnabled("MasterInventory"),
            Heading = Heading,
            SlideHeadings = SlideHeadings,
            IncludeRenderDiagnostics = FeatureEnabled("RenderDiagnostics")
        };
        if (Theme != null) options.Theme = Theme.Resolve(OfficeTheme.FromDocument);
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Style))) options.Style = Style;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Shell))) options.DocumentOutput.Shell = Shell;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(DefaultStyles))) options.DocumentOutput.DefaultStyles = DefaultStyles;
        if (StylesheetHref != null) options.DocumentOutput.StylesheetHref = StylesheetHref;
        if (Title != null) options.DocumentOutput.Title = Title;
        if (BoundSwitch(nameof(IncludeHiddenSlides)) is bool hiddenSlides) options.IncludeHiddenSlides = hiddenSlides;
        if (BoundSwitch(nameof(IncludeHiddenShapes)) is bool hiddenShapes) options.IncludeHiddenShapes = hiddenShapes;
        WriteObject(options);
    }
}
