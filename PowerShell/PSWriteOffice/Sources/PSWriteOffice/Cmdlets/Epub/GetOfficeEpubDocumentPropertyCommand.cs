using System.Management.Automation;
using OfficeIMO.Epub;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Epub;

/// <summary>Gets the primary title, author and language of an EPUB publication.</summary>
/// <para>The properties match the parameters of Set-OfficeEpubDocumentProperty.</para>
/// <example>
///   <summary>Read a book's metadata.</summary>
///   <code>$book | Get-OfficeEpubDocumentProperty</code>
/// </example>
/// <example>
///   <summary>Find books without a language.</summary>
///   <code>Get-ChildItem -Path .\Library -Filter *.epub | ForEach-Object {
///     $book = Open-OfficeEpub -LiteralPath $_.FullName
///     if (-not ($book | Get-OfficeEpubDocumentProperty).Language) { $_.Name }
///     Close-OfficeEpub -Document $book
/// }</code>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeEpubDocumentProperty")]
[OutputType(typeof(PSObject))]
public sealed class GetOfficeEpubDocumentPropertyCommand : OfficeDocumentCmdlet<EpubPublication> {
    /// <inheritdoc />
    protected override void ProcessRecord() {
        EpubPublication publication = GetDocument();
        var properties = new PSObject();
        properties.Properties.Add(new PSNoteProperty("Title", publication.Title));
        properties.Properties.Add(new PSNoteProperty("Author", publication.Creator));
        properties.Properties.Add(new PSNoteProperty("Language", publication.Language));
        WriteObject(properties);
    }
}
