using System.Management.Automation;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Removes the first section matching the supplied name.</summary>
/// <para>The section's slides join the section before it, or the one after it when it's the first. Removing the only section keeps its slides without a section. Use -RemoveSlides to delete them with the section.</para>
/// <example><summary>Remove a section and keep its slides.</summary>
/// <code>Remove-OfficePowerPointSection -Document $deck -Name Appendix</code></example>
/// <example><summary>Remove a section with its slides.</summary>
/// <code>Remove-OfficePowerPointSection -Document $deck -Name Drafts -RemoveSlides</code></example>
[Cmdlet(VerbsCommon.Remove, "OfficePowerPointSection", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(void))]
public sealed class RemoveOfficePowerPointSectionCommand : OfficeCmdlet {
    /// <summary>Gets or sets the live document; omission uses its enclosing content block.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public PowerPointDocument? Document { get; set; }

    /// <summary>Gets or sets the section name.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Name { get; set; } = string.Empty;

    /// <summary>Gets or sets whether the section's slides are deleted with it.</summary>
    [Parameter]
    public SwitchParameter RemoveSlides { get; set; }

    /// <summary>Gets or sets whether name matching is case-sensitive.</summary>
    [Parameter]
    public SwitchParameter CaseSensitive { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var document = ResolveDocument(Document);
        if (!ShouldProcess(Name, RemoveSlides ? "Remove section and its slides" : "Remove section")) return;
        try {
            if (!document.RemoveSection(Name, RemoveSlides, ignoreCase: !CaseSensitive)) {
                WriteError(OfficeError.Create(new ItemNotFoundException("Section '" + Name + "' was not found."),
                    "section-not-found", Name, ErrorCategory.ObjectNotFound));
            }
        } catch (ArgumentException error) { InvalidArgument(error, document); }
    }
}
