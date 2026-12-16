using System.Management.Automation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Adds a quotation and attribution to the current designed slide.</summary>
/// <example>
///   <summary>Add a customer quote.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>PowerPointSlide {
///     PowerPointQuote 'The new intake form cut our wait time in half.' 'Anna Nowak, East depot'
/// }</code>
///   <para>A slide with only a quote gets the Quote layout.</para>
/// </example>
/// <example>
///   <summary>Close a review with feedback.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$comments = Import-OfficeExcel -Path .\Survey\Results.xlsx -Sheet 'Comments'
/// $best = $comments | Sort-Object -Property Rating -Descending | Select-Object -First 1
/// New-OfficePowerPoint -Path .\Survey\Review.pptx -Author 'Service desk' -Date (Get-Date) {
///     PowerPointSlide -Title 'Service desk survey' -Subtitle 'October 2026'
///     PowerPointSlide {
///         PowerPointQuote $best.Comment "$($best.Name), $($best.Site)"
///     }
///     PowerPointSlide -Title 'Thank you'
/// }</code>
///   <para>Puts the top-rated survey comment on its own slide before the closing slide.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointQuote", DefaultParameterSetName = "Text")]
[OutputType(typeof(void))]
[Alias("PowerPointQuote") ]
public sealed class AddOfficePowerPointQuoteCommand : OfficeCmdlet {
    /// <summary>Gets or sets the text.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Text")]
    public string Text { get; set; } = string.Empty;
    /// <summary>Gets or sets the attribution.</summary>
    [Parameter(Position = 1)]
    public string? Attribution { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try { PowerPointContentScope.Add(new PowerPointLayoutQuote(Text, Attribution)); }
        catch (ArgumentException error) { InvalidArgument(error, this); }
    }
}
