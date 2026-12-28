using System.Collections;
using System.Threading;

namespace OfficeIMO.Markdown;

/// <summary>
/// The Markdown text of a row whose content is its typed cells. Writers use the cells, so the text is written only
/// when it is read.
/// </summary>
internal sealed class TableCellTextRow : IReadOnlyList<string> {
    private static long s_lastContentId;

    private readonly IReadOnlyList<TableCell> _cells;
    private string[]? _texts;

    internal TableCellTextRow(IReadOnlyList<TableCell> cells) => _cells = cells;

    /// <summary>Stands for the text in <see cref="TableBlock.ComputeContentSignature"/>: a row never changes its text.</summary>
    internal ulong ContentId { get; } = unchecked((ulong)Interlocked.Increment(ref s_lastContentId));

    public int Count => _cells.Count;

    public string this[int index] => Texts[index];

    public IEnumerator<string> GetEnumerator() => ((IEnumerable<string>)Texts).GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>Writes the text now, for cells that are about to change.</summary>
    internal void Keep() => _ = Texts;

    private string[] Texts => _texts ??= WriteTexts();

    private string[] WriteTexts() {
        // The text does not depend on the options of a document that is being written meanwhile.
        using var scope = MarkdownRenderContext.Suspend();
        var texts = new string[_cells.Count];
        for (int i = 0; i < texts.Length; i++) {
            texts[i] = _cells[i].Markdown.Replace("  \n", "<br>");
        }

        return texts;
    }
}
