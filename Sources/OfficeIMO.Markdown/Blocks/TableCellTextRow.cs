using System.Collections;
using System.Threading;

namespace OfficeIMO.Markdown;

/// <summary>
/// The Markdown text of a row whose content is its typed cells. Writers use the cells, so the text is written only
/// when it is read.
/// </summary>
internal sealed class TableCellTextRow : IReadOnlyList<string> {
    private static long s_lastContentId;

    // Let go once the texts are written, so a row that is kept does not hold the document of its cells.
    private IReadOnlyList<TableCell>? _cells;
    private string[]? _texts;

    internal TableCellTextRow(IReadOnlyList<TableCell> cells) {
        _cells = cells;
        Count = cells.Count;
    }

    /// <summary>Stands for the text in <see cref="TableBlock.ComputeContentSignature"/>: a row never changes its text.</summary>
    internal ulong ContentId { get; } = unchecked((ulong)Interlocked.Increment(ref s_lastContentId));

    public int Count { get; }

    public string this[int index] => Texts[index];

    public IEnumerator<string> GetEnumerator() => ((IEnumerable<string>)Texts).GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>Writes the text now, for cells that are about to change.</summary>
    internal void Keep() => _ = Texts;

    private string[] Texts {
        get {
            // Several threads may read the row: the texts are in place before the cells are gone.
            IReadOnlyList<TableCell>? cells = Volatile.Read(ref _cells);
            if (cells == null) return _texts!;
            string[] texts = WriteTexts(cells);
            _texts = texts;
            Volatile.Write(ref _cells, null);
            return texts;
        }
    }

    private static string[] WriteTexts(IReadOnlyList<TableCell> cells) {
        // The text does not depend on the options of a document that is being written meanwhile.
        using var scope = MarkdownRenderContext.Suspend();
        var texts = new string[cells.Count];
        for (int i = 0; i < texts.Length; i++) {
            texts[i] = cells[i].Markdown.Replace("  \n", "<br>");
        }

        return texts;
    }
}
