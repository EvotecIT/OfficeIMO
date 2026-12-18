using System.Management.Automation;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Removes selected native slides or one-based slide positions.</summary>
/// <example><summary>Remove two positions without shifts changing the selection.</summary>
/// <code>Remove-OfficePowerPointSlide -Document $deck -Slide 1, 3 -Confirm:$false</code></example>
/// <example><summary>Remove the last slide of a piped deck.</summary>
/// <code>$deck | Remove-OfficePowerPointSlide $deck.Slides.Count</code></example>
/// <example><summary>Preview removal of a native slide.</summary>
/// <code>$slide | Remove-OfficePowerPointSlide -WhatIf</code></example>
[Cmdlet(VerbsCommon.Remove, "OfficePowerPointSlide", SupportsShouldProcess = true, DefaultParameterSetName = "Slide")]
[OutputType(typeof(void))]
public sealed class RemoveOfficePowerPointSlideCommand : OfficeCmdlet {
    /// <summary>Gets or sets the document for numeric selection, also from the pipeline; omission uses the enclosing scope or native slide owner.</summary>
    [Parameter(ValueFromPipeline = true), ValidateNotNull]
    public PowerPointDocument? Document { get; set; }
    /// <summary>Gets or sets native slides or their one-based positions; each argument array is resolved before removal.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Slide"), PowerPointSlideTransformation, ValidateNotNullOrEmpty]
    public PowerPointSlideSelector[] Slide { get; set; } = Array.Empty<PowerPointSlideSelector>();

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var document = Document ?? OfficeDocumentContext.Find<PowerPointDocument>()
            ?? Slide.Select(selection => selection.Slide?.OwnerDocument).FirstOrDefault(owner => owner != null);
        try {
            document = ResolveDocument(document);
            // Resolve the complete selection before mutation, then remove from the end to preserve numeric positions.
            var selected = Slide.Select(selection => selection.Resolve(document)).Distinct()
                .OrderByDescending(slide => slide.Index).ToArray();
            foreach (PowerPointSlide slide in selected) {
                int index = slide.Index;
                if (ShouldProcess("Slide " + (index + 1), "Remove slide")) {
                    document.RemoveSlide(index);
                }
            }
        } catch (ArgumentException error) { InvalidArgument(error, Slide); }
        catch (Exception error) when (error is not (PipelineStoppedException or ActionPreferenceStopException)) {
            ItemError(error, "powerpoint-slide-remove-failed", Slide);
        }
    }
}
