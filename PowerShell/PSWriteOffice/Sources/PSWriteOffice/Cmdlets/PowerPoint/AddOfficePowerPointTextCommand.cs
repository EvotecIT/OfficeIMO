using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Adds a live styled run to the enclosing paragraph or list item, or starts a slide paragraph.</summary>
/// <example><summary>Link a status label.</summary>
/// <code>PowerPointParagraph { PowerPointText 'Service status' -Bold -Link 'https://status.contoso.com' }</code></example>
/// <example>
///   <summary>Write a status slide with styled runs and a link.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$services = Import-OfficeExcel -Path .\Reports\Ops-October.xlsx -Sheet 'Status'
/// New-OfficePowerPoint -Path .\Reports\Status-Weekly.pptx {
///     PowerPointSlide -Title 'Weekly status' -Subtitle 'Customer-facing services'
///     PowerPointSlide -Title 'Service status' {
///         PowerPointList {
///             foreach ($service in $services) {
///                 $color = if ($service.State -eq 'Healthy') { 'Success' } else { 'Warning' }
///                 PowerPointListItem {
///                     PowerPointText "$($service.Name): " -Bold
///                     PowerPointText $service.State -Color $color
///                 }
///             }
///         }
///         PowerPointParagraph {
///             PowerPointText 'Live view: '
///             PowerPointText 'status.contoso.com' -Link 'https://status.contoso.com'
///         }
///     }
/// }</code>
///   <para>Builds list items from styled runs that color each service by its state and links to the live dashboard.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointText", DefaultParameterSetName = "Text")]
[OutputType(typeof(PowerPointTextRun))]
[Alias("PowerPointText") ]
public sealed class AddOfficePowerPointTextCommand : OfficeCmdlet {
    /// <summary>Gets or sets the text to append.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Text"), AllowEmptyString]
    public string Text { get; set; } = string.Empty;
    /// <summary>Gets or sets bold formatting.</summary>
    [Parameter]
    public SwitchParameter Bold { get; set; }
    /// <summary>Gets or sets italic formatting.</summary>
    [Parameter]
    public SwitchParameter Italic { get; set; }
    /// <summary>Gets or sets strike-through formatting.</summary>
    [Parameter]
    public SwitchParameter Strikethrough { get; set; }
    /// <summary>Gets or sets the native underline style.</summary>
    [Parameter]
    public OfficeTextDecorationStyle? Underline { get; set; }
    /// <summary>Gets or sets text color or a theme role.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? Color { get; set; }
    /// <summary>Gets or sets the text background (highlight) color.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? BackgroundColor { get; set; }
    /// <summary>Gets or sets the font family.</summary>
    [Parameter]
    public string? Font { get; set; }
    /// <summary>Gets or sets the font size; numbers mean points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Size { get; set; }
    /// <summary>Normal, superscript or subscript baseline, retaining rich-run positioning.</summary>
    [Parameter]
    public OfficeTextBaseline? Baseline { get; set; }
    /// <summary>Gets or sets the hyperlink target.</summary>
    [Parameter]
    public string? Link { get; set; }
    /// <summary>Gets or sets alignment when starting a paragraph directly in the slide or column.</summary>
    [Parameter]
    public OfficeAlignment? Alignment { get; set; }
    /// <summary>Gets or sets whether to emit the native run.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var scope = PowerPointContentScope.Current;
        var textScope = PowerPointTextScope.Current;
        if (scope == null && textScope == null) { InvalidArgument(new ArgumentException("Invoke PowerPointText inside a slide or text content block."), Text); return; }
        var paragraph = textScope?.Paragraph;
        if (paragraph == null && textScope?.HasTextBody == true) paragraph = textScope.TextParagraph();
        PowerPointLayoutNativeText? body = null;
        if (paragraph == null) {
            body = scope!.CreateTextBody();
            paragraph = body.Box.AddParagraph();
            paragraph.ClearInlineContent();
            if (Alignment.HasValue) paragraph.Alignment = PowerPointTextFormatting.Alignment(Alignment.Value);
        }
        PowerPointTextRun? run = null;
        try {
            run = paragraph.AddText(Text);
            if (textScope != null) PowerPointTextFormatting.Apply(run, textScope, BoundSwitch(nameof(Bold)), BoundSwitch(nameof(Italic)), BoundSwitch(nameof(Strikethrough)), Underline, Color, BackgroundColor, Font, Size, Link);
            else PowerPointTextFormatting.Apply(run, scope!, BoundSwitch(nameof(Bold)), BoundSwitch(nameof(Italic)), BoundSwitch(nameof(Strikethrough)), Underline, Color, BackgroundColor, Font, Size, Link);
            if (Baseline.HasValue) run.BaselinePercent = Baseline.Value switch {
                OfficeTextBaseline.Superscript => 30D,
                OfficeTextBaseline.Subscript => -25D,
                _ => null
            };
            if (body != null) scope!.Blocks.Add(new PowerPointLayoutText(Text) { NativeBody = body });
            if (PassThru) WriteObject(run);
        } catch {
            if (body != null) scope!.DiscardTextBody(body);
            else if (run != null) PowerPointTextRun.DiscardContent(run.Element, run.OwnerPartRef, run.SlidePartRef);
            throw;
        }
    }
}
