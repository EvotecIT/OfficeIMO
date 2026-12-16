using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Adds content to a section header.</summary>
/// <para>Ensures the requested header part (default/first/even) exists and executes the DSL scriptblock within it.</para>
/// <example>
///   <summary>Create a default header.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Add-OfficeWordSection { Add-OfficeWordHeader { Add-OfficeWordParagraph -Text 'Confidential' -Style Heading3 } }</code>
///   <para>Creates a section header that prints “Confidential”.</para>
/// </example>
/// <example>
///   <summary>Use a logo header and a different first page.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeWord -Path .\Reports\Q3-Service-Report.docx {
///     WordHeader -Type First {
///         WordParagraph 'Contoso IT · Service report'
///     }
///     WordHeader {
///         WordParagraph {
///             WordImage -Path .\Assets\Logo.png -Width 2.5cm
///             WordText '  Q3 2026 service report'
///         }
///     }
///     WordHeading 'Q3 2026 service report'
/// }</code>
///   <para>Shows the logo and title on later pages while the cover page gets its own header.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeWordHeader", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordHeader))]
[Alias("WordHeader") ]
public sealed class AddOfficeWordHeaderCommand : PSWriteOffice.Cmdlets.OfficeMutationCmdlet {
    /// <summary>The header type to modify.</summary>
    [Parameter]
    public OfficeHeaderFooterKind Type { get; set; } = OfficeHeaderFooterKind.Default;

    /// <summary>DSL scriptblock to execute inside the header.</summary>
    [Parameter(Position = 0, ParameterSetName = "Default")]
    public ScriptBlock? Content { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var context = WordDslContext.Require(this);
        var section = context.RequireSection();
        var setup = section.PageSetup;
        var header = Type switch {
            OfficeHeaderFooterKind.First => setup.FirstPageHeader,
            OfficeHeaderFooterKind.Even => setup.EvenPageHeader,
            _ => setup.Header
        };

        using (context.Push(header)) {
            Content?.InvokeReturnAsIs();
        }
        WritePassThru(header);
    }
}