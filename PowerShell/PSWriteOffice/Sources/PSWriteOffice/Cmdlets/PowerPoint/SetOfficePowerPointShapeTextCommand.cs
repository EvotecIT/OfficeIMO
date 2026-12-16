using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;
using System.Management.Automation;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Sets text on an existing PowerPoint text box or slide placeholder.</summary>
/// <para>
/// Accepts a <see cref="PowerPointTextBox"/> object or a <see cref="PowerPointShapeInfo"/> record returned by
/// <c>Get-OfficePowerPointShape</c>, or selects a placeholder of a slide with -Type and -Index. The existing text box keeps
/// its type, index and geometry. Use a New-OfficePowerPoint or Open-OfficePowerPoint content block to save completed edits atomically.
/// </para>
/// <example>
///   <summary>Find a text box and replace its text.</summary>
///   <code>Get-OfficePowerPointShape -Document $ppt -Text 'Draft' -Kind TextBox |
///     Set-OfficePowerPointShapeText -Text 'Ready'</code>
///   <para>Accepts shape metadata returned by <c>Get-OfficePowerPointShape</c>.</para>
/// </example>
/// <example>
///   <summary>Update a status banner in a loaded deck.</summary>
///   <code>$ppt = Open-OfficePowerPoint -Path .\Release.pptx
/// Get-OfficePowerPointShape -Document $ppt -Text 'Status marker' -Kind TextBox |
///     Set-OfficePowerPointShapeText -Text 'Status marker: Ready for launch'
/// Save-OfficePowerPoint -Document $ppt
/// Close-OfficePowerPoint -Document $ppt</code>
///   <para>Searches the existing deck, edits the matched text box, and saves the presentation.</para>
/// </example>
/// <example>
///   <summary>Update an existing title placeholder on slide one.</summary>
///   <code>Open-OfficePowerPoint -Path ./Review.pptx {
///     Set-OfficePowerPointShapeText -Slide 1 -Type Title -Text 'Quarterly review'
/// }</code>
/// </example>
/// <example>
///   <summary>Fill an existing Body placeholder on slide two with rich paragraphs.</summary>
///   <code>Open-OfficePowerPoint -Path ./Review.pptx {
///     Set-OfficePowerPointShapeText -Slide 2 -Type Body -Content {
///         PowerPointParagraph { PowerPointText 'Status: ' -Bold; PowerPointText 'Healthy' }
///         PowerPointParagraph 'All regions are operational.'
///     }
/// }</code>
///   <para>Use <c>Get-OfficePowerPointPlaceholder -Slide 2</c> inside the open presentation to check the placeholder types in your template.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficePowerPointShapeText", DefaultParameterSetName = ParameterSetText)]
[OutputType(typeof(PowerPointTextBox))]
public sealed class SetOfficePowerPointShapeTextCommand : OfficeCmdlet
{
    private const string ParameterSetText = "Text";
    private const string ParameterSetContent = "Content";
    private const string ParameterSetPlaceholderText = "PlaceholderText";
    private const string ParameterSetPlaceholderContent = "PlaceholderContent";

    /// <summary>PowerPoint text box or shape-info record for a text box to update.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = ParameterSetText)]
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = ParameterSetContent)]
    public object InputObject { get; set; } = null!;

    /// <summary>Native slide or one-based slide number holding the placeholder; omission uses the current slide block.</summary>
    [Parameter(ParameterSetName = ParameterSetPlaceholderText)]
    [Parameter(ParameterSetName = ParameterSetPlaceholderContent)]
    [PowerPointSlideTransformation]
    public PowerPointSlideSelector? Slide { get; set; }

    /// <summary>Placeholder type to update.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetPlaceholderText)]
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetPlaceholderContent)]
    public PowerPointPlaceholderType Type { get; set; }

    /// <summary>Optional native placeholder index within the selected type.</summary>
    [Parameter(ParameterSetName = ParameterSetPlaceholderText)]
    [Parameter(ParameterSetName = ParameterSetPlaceholderContent)]
    public uint? Index { get; set; }

    /// <summary>Leave the slide unchanged when the placeholder is absent; the content callback is not run.</summary>
    [Parameter(ParameterSetName = ParameterSetPlaceholderText)]
    [Parameter(ParameterSetName = ParameterSetPlaceholderContent)]
    public SwitchParameter IgnoreMissing { get; set; }

    /// <summary>Replacement text. A null or empty value clears the text box.</summary>
    [Parameter(Mandatory = true, Position = 1, ParameterSetName = ParameterSetText)]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = ParameterSetPlaceholderText)]
    [AllowNull, AllowEmptyString]
    public string? Text { get; set; }

    /// <summary>Replacement rich paragraphs and runs, using PowerPointParagraph and PowerPointText.</summary>
    [Parameter(Mandatory = true, Position = 1, ParameterSetName = ParameterSetContent)]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = ParameterSetPlaceholderContent)]
    [ValidateNotNull]
    public ScriptBlock? Content { get; set; }

    /// <summary>Emit the updated text box so additional OfficeIMO operations can continue.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        if (ParameterSetName is ParameterSetText or ParameterSetContent) {
            Apply(ResolveTextBox(InputObject));
            return;
        }
        try {
            var slide = PowerPointManualPlacement.Resolve(Slide).Slide;
            var placeholder = slide.GetPlaceholder(Type, Index);
            if (placeholder == null) {
                if (IgnoreMissing) return;
                throw new ArgumentException("Placeholder was not found on the selected slide.");
            }
            Apply(placeholder);
        } catch (Exception error) {
            if (error is PipelineStoppedException or ActionPreferenceStopException) throw;
            if (PowerPointContentScope.Current != null)
                ThrowTerminatingError(OfficeError.Create(error, "powerpoint-placeholder-edit-failed", Slide, ErrorCategory.InvalidArgument));
            if (error is ArgumentException argument) InvalidArgument(argument, Slide);
            else ItemError(error, "powerpoint-placeholder-edit-failed", Slide);
        }
    }

    private void Apply(PowerPointTextBox textBox)
    {
        if (Content != null) {
            var document = textBox.OwnerSlide?.OwnerDocument ?? throw new PSArgumentException("The text box has no owning document.", nameof(InputObject));
            textBox.Text = string.Empty;
            textBox.Paragraphs[0].ClearInlineContent();
            using (OfficeDocumentContext.Push(document))
            using (OfficeDocumentContext.Push(new PowerPointTextScope(document, textBox))) Content.Invoke();
        } else {
            textBox.Text = Text ?? string.Empty;
        }
        if (PassThru.IsPresent) WriteObject(textBox);
    }

    private static PowerPointTextBox ResolveTextBox(object input)
    {
        if (input is PSObject psObject)
        {
            input = psObject.BaseObject;
        }

        return input switch
        {
            PowerPointTextBox textBox => textBox,
            PowerPointShapeInfo { Shape: PowerPointTextBox textBox } => textBox,
            _ => throw new PSArgumentException("Input object must be a PowerPoint text box or shape info for a text box.", nameof(InputObject))
        };
    }
}
