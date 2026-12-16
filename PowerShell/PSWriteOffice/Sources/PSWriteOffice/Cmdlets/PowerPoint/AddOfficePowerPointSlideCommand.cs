using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Adds a designed slide, choosing its layout from typed content unless Layout is supplied.</summary>
/// <example>
/// <summary>Create a service review.</summary>
/// <code>New-OfficePowerPoint -Path .\Review.pptx {
///     PowerPointSlide -Title 'Service review' -Subtitle 'October 2026'
///     PowerPointSlide -Title 'Signals' { PowerPointCard 'Availability' -Text 'All regions healthy' }
/// }</code>
/// </example>
/// <example>
///   <summary>Let the content choose each layout.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$incidents = Import-OfficeExcel -Path .\Reports\Ops-October.xlsx -Sheet 'Incidents'
/// New-OfficePowerPoint -Path .\Reports\Service-Review-October.pptx -Theme Modern {
///     PowerPointSlide -Title 'Service review' -Subtitle 'October 2026' -Eyebrow 'IT operations'
///     PowerPointSlide -Title 'Health'
///     PowerPointSlide -Title 'Service health' {
///         PowerPointKpi '99.95%' 'Availability' -Change '+0.02 pt'
///         PowerPointKpi '182 ms' 'Median latency' -Change '-14 ms'
///         PowerPointKpi '7' 'Priority incidents' -Change '+2' -Color Warning
///     }
///     PowerPointSlide -Title 'Incidents by service' {
///         PowerPointChart -InputObject $incidents -Category Service -Value Count -Type Bar
///         PowerPointTable -InputObject $incidents -Property Service, Count, MeanTimeToRestore
///     }
///     PowerPointSlide -Title 'Change process' {
///         PowerPointStep 'Request' 'Raised in the service desk'
///         PowerPointStep 'Review' 'CAB approves risk and window'
///         PowerPointStep 'Deploy' 'Automated with rollback'
///         PowerPointStep 'Verify' 'Health checks close the change'
///     }
/// }</code>
///   <para>Builds a service review where the first slide becomes the cover, a title-only slide becomes a section divider, metrics give a KPI slide, steps give a process slide and two blocks sit side by side.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointSlide", DefaultParameterSetName = "Content")]
[OutputType(typeof(PowerPointSlide))]
[Alias("PowerPointSlide") ]
public sealed class AddOfficePowerPointSlideCommand : OfficeDocumentCmdlet<PowerPointDocument> {
    /// <summary>Gets or sets the slide's typed content block.</summary>
    [Parameter(Position = 0, ParameterSetName = "Content")]
    public ScriptBlock? Content { get; set; }
    /// <summary>Gets or sets the slide title.</summary>
    [Parameter]
    public string? Title { get; set; }
    /// <summary>Gets or sets the subtitle.</summary>
    [Parameter]
    public string? Subtitle { get; set; }
    /// <summary>Gets or sets the small label above the title.</summary>
    [Parameter]
    public string? Eyebrow { get; set; }
    /// <summary>Gets or sets the caption of the coverage panel.</summary>
    [Parameter]
    public string? MapLabel { get; set; }
    /// <summary>Gets or sets a designed layout; omission selects it from content.</summary>
    [Parameter]
    public PowerPointLayout Layout { get; set; } = PowerPointLayout.Auto;
    /// <summary>Gets or sets a specific template layout by name, one-based position, native type or returned metadata.</summary>
    [Parameter, PowerPointLayoutTransformation, ValidateNotNull]
    public PowerPointLayoutSelector? TemplateLayout { get; set; }
    /// <summary>Gets or sets a one-based master position for a template layout; defaults to the first.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int Master { get; set; } = 1;
    /// <summary>Gets or sets a deterministic design seed for this slide.</summary>
    [Parameter]
    public string? Seed { get; set; }
    /// <summary>Gets or sets whether this slide omits its footer.</summary>
    [Parameter]
    public SwitchParameter NoFooter { get; set; }
    /// <summary>Gets or sets whether this slide omits its slide number.</summary>
    [Parameter]
    public SwitchParameter NoSlideNumber { get; set; }
    /// <summary>Gets or sets the background color for this slide and its continuations, including theme roles.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor BackgroundColor { get; set; }
    /// <summary>Gets or sets a literal local background image path for this slide and its continuations.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? BackgroundImage { get; set; }
    /// <summary>Gets or sets the transition for this slide and its continuations.</summary>
    [Parameter]
    public PowerPointSlideTransition Transition { get; set; }
    /// <summary>Gets or sets whether the created physical slides are returned.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var document = GetDocument();
        if (ReferenceEquals(PowerPointContentScope.Current?.Document, document)) {
            InvalidArgument(new ArgumentException("A slide cannot be nested inside another slide of the same document."), document);
            return;
        }
        PowerPointTemplateLayoutInfo? template;
        string? image;
        bool backgroundBound = MyInvocation.BoundParameters.ContainsKey(nameof(BackgroundColor));
        bool transitionBound = MyInvocation.BoundParameters.ContainsKey(nameof(Transition));
        try {
            if (MyInvocation.BoundParameters.ContainsKey(nameof(Master)) && TemplateLayout == null)
                throw new ArgumentException("Master requires TemplateLayout.", nameof(Master));
            if (backgroundBound && BackgroundImage != null)
                throw new ArgumentException("Choose BackgroundColor or BackgroundImage for one slide.");
            if (transitionBound && !Enum.IsDefined(typeof(PowerPointSlideTransition), Transition))
                throw new ArgumentException("Choose a supported slide transition.", nameof(Transition));
            template = TemplateLayout?.Resolve(document, Master, MyInvocation.BoundParameters.ContainsKey(nameof(Master)));
            image = BackgroundImage == null ? null : OfficePath.ResolveInput(SessionState, BackgroundImage, literal: true)[0];
        }
        catch (ArgumentException error) { InvalidArgument(error, TemplateLayout); return; }
        using var content = new PowerPointContentScope(document);
        // The native transaction is rolled back if collection or layout fails.
        using (OfficeDocumentContext.Push(document))
        using (OfficeDocumentContext.Push(content)) Content?.Invoke();
        try {
            string? seed = Seed ?? document.LayoutDeck.Seed;
            var slide = new PowerPointContentPlanSlide(Title, content.Blocks, Layout, Subtitle, seed) {
                Eyebrow = Eyebrow, MapLabel = MapLabel, NoFooter = NoFooter, NoSlideNumber = NoSlideNumber, TemplateLayout = template
            };
            var options = PowerPointCompositionOptions.FromDesign(document.LayoutDeck.Design ?? PowerPointDeckDesign.FromBrand(
                document.GetThemeColor(OfficeColorRole.Accent1) ?? OfficeColor.Parse("#2563EB"), seed ?? "document"));
            options.ApplyTheme = false;
            var result = content.Complete(slide, options, physicalSlides => {
                foreach (var physical in physicalSlides) {
                    if (image != null) physical.BackgroundImage(image);
                    else if (backgroundBound) physical.BackgroundColor(BackgroundColor);
                    if (transitionBound) physical.Transition = Transition;
                }
            });
            if (PassThru) foreach (var physical in result) WriteObject(physical);
        } catch (ArgumentException error) { InvalidArgument(error, document); }
        catch (Exception error) when (error is not (PipelineStoppedException or ActionPreferenceStopException)) {
            ItemError(error, "powerpoint-slide-create-failed", document);
        }
    }
}
