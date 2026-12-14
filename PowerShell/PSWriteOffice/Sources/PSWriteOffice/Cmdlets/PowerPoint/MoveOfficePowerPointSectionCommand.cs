using System.Management.Automation;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Moves the first section matching the supplied name, with its slides, to a new position.</summary>
/// <example><summary>Make a section the first one.</summary>
/// <code>Move-OfficePowerPointSection -Document $deck -Name Summary -Position 1</code></example>
/// <example><summary>Return the moved section.</summary>
/// <code>$section = Move-OfficePowerPointSection -Document $deck -Name Appendix -Position 4 -PassThru</code></example>
[Cmdlet(VerbsCommon.Move, "OfficePowerPointSection", DefaultParameterSetName = "Document")]
[OutputType(typeof(PowerPointSectionInfo))]
public sealed class MoveOfficePowerPointSectionCommand : OfficeCmdlet {
    /// <summary>Gets or sets the live document; omission uses its enclosing content block.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public PowerPointDocument? Document { get; set; }

    /// <summary>Gets or sets the section name.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Name { get; set; } = string.Empty;

    /// <summary>Gets or sets the position the section moves to, starting at 1.</summary>
    [Parameter(Mandatory = true, Position = 1)]
    [ValidateRange(1, int.MaxValue)]
    public int Position { get; set; }

    /// <summary>Gets or sets whether name matching is case-sensitive.</summary>
    [Parameter]
    public SwitchParameter CaseSensitive { get; set; }

    /// <summary>Gets or sets whether the moved section is returned.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var document = ResolveDocument(Document);
        try {
            var comparison = CaseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            var selected = document.GetSections().FirstOrDefault(section => string.Equals(section.Name, Name, comparison));
            if (string.IsNullOrEmpty(selected.Id) || !document.MoveSection(Name, Position - 1, ignoreCase: !CaseSensitive)) {
                WriteError(OfficeError.Create(new ItemNotFoundException("Section '" + Name + "' was not found."),
                    "section-not-found", Name, ErrorCategory.ObjectNotFound));
                return;
            }
            if (PassThru) WriteObject(document.GetSections().Single(section => section.Id == selected.Id));
        } catch (ArgumentException error) { InvalidArgument(error, document); }
    }
}
