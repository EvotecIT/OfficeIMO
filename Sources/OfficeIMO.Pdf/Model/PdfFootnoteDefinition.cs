namespace OfficeIMO.Pdf;

/// <summary>An immutable, document-owned footnote composed with the ordinary PDF flow API.</summary>
/// <remarks>Reference the definition from a styled <see cref="PdfTextRun"/>. Pagination and continuation state belong to each serialization.
/// Notes of a page that starts with text columns fill columns of the same width. A note that continues in another width wraps again;
/// tables, lists and panels keep the lines they started with, so finish such a note before reducing the usable width.</remarks>
public sealed class PdfFootnoteDefinition {
    // Set once any definition exists in the process; until then no block can hold a footnote reference.
    internal static volatile bool AnyCreated;

    internal PdfFootnoteDefinition(PdfDocument owner, IReadOnlyList<IPdfBlock> blocks, PdfFootnoteOptions options,
        IReadOnlyList<IPdfBlock> separator, IReadOnlyList<IPdfBlock> continuationSeparator,
        IReadOnlyList<IPdfBlock> continuationNotice) {
        AnyCreated = true;
        Owner = owner;
        Blocks = blocks;
        Placement = options.Placement;
        Separator = separator;
        ContinuationSeparator = continuationSeparator;
        ContinuationNotice = continuationNotice;
        ReserveContinuationNoticeSpaceOnFinalPage = options.ReserveContinuationNoticeSpaceOnFinalPage;
        SharesPageAfterBreak = options.SharesPageAfterBreak;
        SharesPageAfterAnyBreak = options.SharesPageAfterAnyBreak;
        StaysInTextColumn = options.StaysInTextColumn;
        NoteColumnCount = options.NoteColumnCount;
    }

    /// <summary>
    /// Brings numbers that depend on the page of their reference up to date; false when one is different. With
    /// <paramref name="keep"/> they are only compared.
    /// </summary>
    internal static bool UpdateNumbers(IReadOnlyDictionary<PdfFootnoteDefinition, int> pages, bool keep) =>
        pages.Count == 0 || pages.Keys.First().Owner.UpdateFootnoteNumbers?.Invoke(pages, keep) != false;

    internal PdfDocument Owner { get; }
    internal IReadOnlyList<IPdfBlock> Blocks { get; }
    internal IReadOnlyList<IPdfBlock> Separator { get; }
    internal IReadOnlyList<IPdfBlock> ContinuationSeparator { get; }
    internal IReadOnlyList<IPdfBlock> ContinuationNotice { get; }
    internal bool ReserveContinuationNoticeSpaceOnFinalPage { get; }
    internal bool SharesPageAfterBreak { get; }
    internal bool SharesPageAfterAnyBreak { get; }
    internal bool StaysInTextColumn { get; }
    internal int NoteColumnCount { get; }
    /// <summary>Placement selected when this definition was composed.</summary>
    public PdfFootnotePlacement Placement { get; }
}

/// <summary>Vertical placement of page-associated footnotes within the body frame.</summary>
public enum PdfFootnotePlacement {
    /// <summary>Align the accepted footnote fragment to the bottom of the page's body frame, above any running footer.</summary>
    BottomOfPage,
    /// <summary>Place the accepted footnote fragment immediately beneath the page's body text.</summary>
    BeneathText
}

/// <summary>Composition options captured by <see cref="PdfContentBuilder.DefineFootnote"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfFootnoteOptions {
    // Word conversion composes a section's shared stories once, then reuses the
    // validated, document-owned blocks for its remaining note definitions.
    internal PdfDocument? SharedDecorationOwner { get; private set; }
    internal IReadOnlyList<IPdfBlock>? SharedSeparator { get; private set; }
    internal IReadOnlyList<IPdfBlock>? SharedContinuationSeparator { get; private set; }
    internal IReadOnlyList<IPdfBlock>? SharedContinuationNotice { get; private set; }

    /// <summary>Whether text after a page break that keeps an empty page starts above the last part of a continued note, instead of on a page after it.</summary>
    internal bool SharesPageAfterBreak { get; set; }

    /// <summary>The same for a page break that adds no empty page, such as the one before a paragraph that starts a page.</summary>
    internal bool SharesPageAfterAnyBreak { get; set; }

    /// <summary>
    /// Whether the note stands below the text column of its reference, with a separator of its own, and goes on in the next
    /// column. A section or text columns that follow such notes start a new page.
    /// </summary>
    internal bool StaysInTextColumn { get; set; }

    /// <summary>Over how many columns of equal width the notes of a page are spread. Zero follows the text. The first note of a page decides for all.</summary>
    internal int NoteColumnCount { get; set; }

    /// <summary>The width of such columns and the space between them, in points. Narrow pages take less space than the usual half inch.</summary>
    internal static (double Width, double Gap) GetNoteColumns(double usableWidth, int count) {
        double gap = Math.Min(36D, usableWidth / (2D * count));
        return ((usableWidth - gap * (count - 1)) / count, gap);
    }

    internal void ReuseDecorations(PdfFootnoteDefinition definition) {
        SharedDecorationOwner = definition.Owner;
        SharedSeparator = definition.Separator;
        SharedContinuationSeparator = definition.ContinuationSeparator;
        SharedContinuationNotice = definition.ContinuationNotice;
    }

    /// <summary>Vertical placement. The default is <see cref="PdfFootnotePlacement.BottomOfPage"/>.</summary>
    public PdfFootnotePlacement Placement { get; set; }
    /// <summary>Optional ordinary flow rendered before the first footnote on a page. No separator is invented when omitted.</summary>
    /// <remarks>The first admitted reference selects the page's separator. It remains above all notes when their authored source order differs from admission order.</remarks>
    public Action<PdfContentBuilder>? Separator { get; set; }
    /// <summary>Optional ordinary flow rendered before a continued footnote on a later page.</summary>
    public Action<PdfContentBuilder>? ContinuationSeparator { get; set; }
    /// <summary>Optional ordinary flow rendered after the page's notes when note content continues to another page.</summary>
    /// <remarks>The first admitted note selects the page's notice, as it does the separator.
    /// The notice reserves space before note fragments are accepted and is omitted on the final note page.</remarks>
    public Action<PdfContentBuilder>? ContinuationNotice { get; set; }
    /// <summary>Reserve the measured continuation-notice flow even on a complete or final note page. The default is false.</summary>
    /// <remarks>The first admitted note selects this policy together with the page's notice.
    /// This changes available space; the notice is still painted only when note content continues to another page.</remarks>
    public bool ReserveContinuationNoticeSpaceOnFinalPage { get; set; }
}
