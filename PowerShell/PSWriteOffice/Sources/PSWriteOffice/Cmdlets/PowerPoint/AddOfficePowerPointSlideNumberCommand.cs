using System.Management.Automation;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Inserts a native slide-number field into the current footer.</summary>
/// <example><summary>Show the current slide and total.</summary>
/// <code>PowerPointFooter -Alignment Right { PowerPointSlideNumber -IncludeTotal }</code></example>
/// <example>
///   <summary>Write "Slide N" in a branded footer.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePowerPoint -Path .\Reports\Board-Pack.pptx -Theme Boardroom {
///     PowerPointFooter {
///         PowerPointText 'Board pack, November 2026 | Slide '
///         PowerPointSlideNumber
///     }
///     PowerPointSlide -Title 'Board pack' -Subtitle 'November 2026'
///     PowerPointSlide -Title 'Agenda' {
///         PowerPointList 'Financial results', 'Risk register', 'Approvals'
///     }
/// }</code>
///   <para>Combines footer text and the slide-number field for every slide of the deck.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointSlideNumber", DefaultParameterSetName = "Default")]
[OutputType(typeof(void))]
[Alias("PowerPointSlideNumber") ]
public sealed class AddOfficePowerPointSlideNumberCommand : OfficeCmdlet {
    /// <summary>Append the physical slide count, refreshed when the deck is saved.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter IncludeTotal { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var scope = PowerPointTextScope.Current;
        if (PowerPointFooterScope.Current == null || scope == null)
            throw new PSInvalidOperationException("Invoke PowerPointSlideNumber inside PowerPointFooter.");
        PowerPointDocument.AddFooterNumber(scope.TextParagraph(), IncludeTotal);
    }
}
