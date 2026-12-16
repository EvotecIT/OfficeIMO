using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Copy PDF pages through the native PDF engine.</summary>
/// <example>
///   <summary>Extract pages into a new file</summary>
///   <code>Copy-OfficePdfPage -Path .\Report.pdf -OutputPath .\Summary.pdf -Page '1-3'</code>
///   <para>Copies pages 1 to 3 into a new PDF.</para>
/// </example>
/// <example>
///   <summary>Build an executive extract</summary>
///   <code>Get-ChildItem -Path .\BoardPacks -Filter '*.pdf' | ForEach-Object {
///     $extract = Join-Path -Path .\Extracts -ChildPath "$($_.BaseName)-Executive.pdf"
///     Copy-OfficePdfPage -LiteralPath $_.FullName -OutputPath $extract -Page '1-2,last' -PassThru
/// } | ForEach-Object {
///     Get-OfficeDocumentInfo -Path $_.FullName | Select-Object Path, PageCount
/// }</code>
///   <para>Copies the summary pages and the last page of each board pack into an extract and reports the page count.</para>
/// </example>
[Cmdlet(VerbsCommon.Copy, "OfficePdfPage", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(PdfDocument), typeof(FileInfo))]
public sealed class CopyOfficePdfPageCommand : PdfMutationCmdlet {
    /// <summary>Caller-ordered one-based pages or range expression.</summary>
    [Parameter(Mandatory = true), OfficePageRangeTransformation, ValidateNotNull]
    public OfficePageRange Page { get; set; } = null!;
    /// <inheritdoc />
    protected override string Operation => "Copy PDF pages";
    /// <inheritdoc />
    protected override PdfDocument Apply(PdfDocument document, CancellationToken cancellationToken) =>
        document.Pages.Extract(Page.Selection, cancellationToken);
}
