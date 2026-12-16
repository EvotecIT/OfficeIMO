using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Moves PDF pages to a new position, in a live document, an editing block or file copies.</summary>
/// <example><summary>Make the third page the first one.</summary>
/// <code>Move-OfficePdfPage -Path ./pack.pdf -Page 3 -Position 1 -OutputPath ./reordered.pdf</code></example>
/// <example><summary>Move the first two pages to the end.</summary>
/// <code>Move-OfficePdfPage -Path ./pack.pdf -Page 1-2 -Position ([int]::MaxValue) -OutputPath ./reordered.pdf</code></example>
[Cmdlet(VerbsCommon.Move, "OfficePdfPage", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(PdfDocument), typeof(FileInfo))]
public sealed class MoveOfficePdfPageCommand : PdfMutationCmdlet {
    /// <summary>Pages to move, in the order they should appear: a number, a range such as 2-4, or a list.</summary>
    [Parameter(Mandatory = true), OfficePageRangeTransformation, ValidateNotNull]
    public OfficePageRange Page { get; set; } = null!;
    /// <summary>One-based position of the first moved page in the result. A position past the other pages moves the pages to the end.</summary>
    [Parameter(Mandatory = true), ValidateRange(1, int.MaxValue)]
    public int Position { get; set; }
    /// <inheritdoc />
    protected override string Operation => "Move PDF pages";
    /// <inheritdoc />
    protected override PdfDocument Apply(PdfDocument document, CancellationToken cancellationToken) {
        int count = document.Pages.Count;
        IReadOnlyList<int> moved = Page.Selection.Resolve(count);
        var remaining = Enumerable.Range(1, count).Except(moved).ToList();
        document.Pages.Move(Position <= remaining.Count ? remaining[Position - 1] : count + 1, Page.Selection, cancellationToken);
        return document;
    }
}
