using System.Management.Automation;
using OfficeIMO.Epub;
using PSWriteOffice.Services;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Epub;

/// <summary>Projects chapters to searchable PowerShell objects.</summary>
/// <example>
///   <summary>Projects chapters to searchable PowerShell objects.</summary>
///   <code>$book | Get-OfficeEpubChapter | Select-Object Order, Title, Text</code>
/// </example>
/// <example>
///   <summary>Search a book's chapters.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$book = Open-OfficeEpub -Path .\Library\Policies.epub
/// Get-OfficeEpubChapter -Document $book |
///     Where-Object Text -match 'retention' |
///     Select-Object Order, Title</code>
///   <para>Finds the chapters that mention retention.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeEpubChapter", DefaultParameterSetName = "Default")]
[OutputType(typeof(EpubChapter))]
public sealed class GetOfficeEpubChapterCommand : OfficeDocumentCmdlet<EpubPublication> {
    /// <inheritdoc />
    protected override void ProcessRecord() {
        EpubPublication publication = GetDocument();
        WriteObject(publication.Read().Chapters, enumerateCollection: true);
    }
}
