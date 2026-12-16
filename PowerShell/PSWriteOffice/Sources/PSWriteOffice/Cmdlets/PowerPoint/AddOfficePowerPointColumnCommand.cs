using System.Management.Automation;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Groups typed content into one column of a designed slide.</summary>
/// <example>
///   <summary>Compare two options side by side.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>PowerPointSlide -Title 'Build or buy' {
///     PowerPointColumn -Title 'Build' {
///         PowerPointList 'Full control', 'Six months to first release'
///     }
///     PowerPointColumn -Title 'Buy' {
///         PowerPointList 'Live in six weeks', 'Yearly subscription'
///     }
/// }</code>
///   <para>Groups content into two titled columns, which gives the Comparison layout.</para>
/// </example>
/// <example>
///   <summary>Show before and after a migration.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$before = Import-OfficeExcel -Path .\Projects\Northwind-Costs.xlsx -Sheet 'On-premises'
/// $after = Import-OfficeExcel -Path .\Projects\Northwind-Costs.xlsx -Sheet 'Hosted'
/// New-OfficePowerPoint -Path .\Projects\Northwind-Costs.pptx {
///     PowerPointSlide -Title 'Running costs' -Subtitle 'Before and after the migration'
///     PowerPointSlide -Title 'Yearly cost by item' {
///         PowerPointColumn -Title 'On-premises' {
///             PowerPointChart -InputObject $before -Category Item -Value Cost -Type Pie
///             PowerPointParagraph 'USD 412k per year'
///         }
///         PowerPointColumn -Title 'Hosted' {
///             PowerPointChart -InputObject $after -Category Item -Value Cost -Type Pie
///             PowerPointParagraph 'USD 268k per year'
///         }
///     }
/// }</code>
///   <para>Puts the old and new environments next to each other, each with its own table and chart.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointColumn", DefaultParameterSetName = "Content")]
[OutputType(typeof(void))]
[Alias("PowerPointColumn") ]
public sealed class AddOfficePowerPointColumnCommand : OfficeCmdlet {
    /// <summary>Gets or sets the column's content block.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Content")]
    public ScriptBlock Content { get; set; } = null!;
    /// <summary>Gets or sets the column title.</summary>
    [Parameter]
    public string? Title { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var parent = PowerPointContentScope.Current;
        if (parent == null) {
            InvalidArgument(new ArgumentException("Invoke PowerPointColumn inside PowerPointSlide."), Content);
            return;
        }
        using var column = new PowerPointContentScope(parent.Document, parent);
        using (OfficeDocumentContext.Push(column)) Content.Invoke();
        try { parent.AcceptColumn(column, Title); }
        catch (ArgumentException error) { InvalidArgument(error, Content); }
    }
}
