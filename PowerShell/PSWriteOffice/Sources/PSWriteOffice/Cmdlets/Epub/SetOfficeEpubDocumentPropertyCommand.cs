using System.Management.Automation;
using OfficeIMO.Epub;
using PSWriteOffice.Services;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Epub;

/// <summary>Updates the primary title, language or creator through the package model.</summary>
/// <example>
///   <summary>Updates the primary title, language or creator through the package model.</summary>
///   <code>$book | Set-OfficeEpubDocumentProperty -Title "Operations handbook"</code>
/// </example>
/// <example>
///   <summary>Fix metadata across a library.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-ChildItem -Path .\Library -Filter *.epub | ForEach-Object {
///     $book = Open-OfficeEpub -LiteralPath $_.FullName
///     Set-OfficeEpubDocumentProperty -Document $book -Language en-GB -Author 'Evotec Documentation'
///     Save-OfficeEpub -Document $book
/// }</code>
///   <para>Sets the language and author on every book in a folder and saves each one.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeEpubDocumentProperty", DefaultParameterSetName = "Default")]
[OutputType(typeof(EpubPublication))]
public sealed class SetOfficeEpubDocumentPropertyCommand : OfficeDocumentCmdlet<EpubPublication> {
    /// <summary>New primary title.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? Title { get; set; }

    /// <summary>New BCP 47 language.</summary>
    [Parameter]
    public string? Language { get; set; }

    /// <summary>New primary author.</summary>
    [Parameter]
    public string? Author { get; set; }

    /// <summary>Return the created or changed object.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        EpubPublication publication = GetDocument();
        if (Title != null) publication.Title = Title;
        if (Language != null) publication.Language = Language;
        if (Author != null) publication.Creator = Author;
        if (PassThru.IsPresent) WriteObject(publication);
    }
}
