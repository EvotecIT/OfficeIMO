using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Adds content to a section footer.</summary>
/// <para>Creates or reuses the requested footer part (default/first/even) and runs the DSL script block inside it.</para>
/// <example>
///   <summary>Append page numbers to the default footer.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Add-OfficeWordSection { Add-OfficeWordFooter { Add-OfficeWordPageNumber -IncludeTotal } }</code>
///   <para>Inserts a footer displaying “Page X of Y”.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeWordFooter", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordFooter))]
[Alias("WordFooter") ]
public sealed class AddOfficeWordFooterCommand : PSWriteOffice.Cmdlets.OfficeMutationCmdlet {
    /// <summary>The footer kind (Default/First/Even).</summary>
    [Parameter]
    public OfficeHeaderFooterKind Type { get; set; } = OfficeHeaderFooterKind.Default;

    /// <summary>DSL scriptblock executed within the footer context.</summary>
    [Parameter(Position = 0, ParameterSetName = "Default")]
    public ScriptBlock? Content { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var context = WordDslContext.Require(this);
        var section = context.RequireSection();
        var setup = section.PageSetup;
        var footer = Type switch {
            OfficeHeaderFooterKind.First => setup.FirstPageFooter,
            OfficeHeaderFooterKind.Even => setup.EvenPageFooter,
            _ => setup.Footer
        };

        using (context.Push(footer)) {
            Content?.InvokeReturnAsIs();
        }
        WritePassThru(footer);
    }
}