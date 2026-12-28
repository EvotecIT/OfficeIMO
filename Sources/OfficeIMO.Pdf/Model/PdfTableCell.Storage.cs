using System.Collections;
using System.Collections.ObjectModel;

namespace OfficeIMO.Pdf;

public sealed partial class PdfTableCell {
    // Large tables keep every cell until it is laid out, and most cells hold one run of text and nothing else. Links,
    // fields, images, paragraphs and blocks therefore live in one holder that exists only when a cell has any of them.
    private readonly RareMembers? _rare;

    private sealed class RareMembers {
        internal static readonly RareMembers Default = new();

        internal string? LinkUri { get; private init; }
        internal string? LinkDestinationName { get; private init; }
        internal string? NamedDestinationName { get; private init; }
        internal string? LinkContents { get; private init; }
        internal IReadOnlyList<PdfTableCellCheckBox> CheckBoxes { get; private init; } = Empty<PdfTableCellCheckBox>.List;
        internal IReadOnlyList<PdfTableCellFormField> FormFields { get; private init; } = Empty<PdfTableCellFormField>.List;
        internal IReadOnlyList<PdfTableCellImage> Images { get; private init; } = Empty<PdfTableCellImage>.List;
        internal IReadOnlyList<PdfTableCellParagraph> Paragraphs { get; private init; } = Empty<PdfTableCellParagraph>.List;
        internal IReadOnlyList<IPdfBlock> Blocks { get; private init; } = Array.Empty<IPdfBlock>();
        internal int BlockDepth { get; private init; }
        internal PdfTableCellViewport? Viewport { get; private init; }
        internal double? OrientedRowTextHeight { get; private set; }

        internal static RareMembers? Create(string? linkUri, string? linkDestinationName, string? namedDestinationName, string? linkContents,
            ReadOnlyCollection<PdfTableCellCheckBox> checkBoxes, ReadOnlyCollection<PdfTableCellFormField> formFields, ReadOnlyCollection<PdfTableCellImage> images,
            ReadOnlyCollection<PdfTableCellParagraph> paragraphs, IReadOnlyList<IPdfBlock> blocks, PdfTableCellViewport? viewport) {
            if (linkUri == null && linkDestinationName == null && namedDestinationName == null && linkContents == null && viewport == null &&
                checkBoxes.Count == 0 && formFields.Count == 0 && images.Count == 0 && paragraphs.Count == 0 && blocks.Count == 0) return null;
            return new RareMembers {
                LinkUri = linkUri, LinkDestinationName = linkDestinationName, NamedDestinationName = namedDestinationName, LinkContents = linkContents,
                CheckBoxes = checkBoxes, FormFields = formFields, Images = images, Paragraphs = paragraphs,
                Blocks = blocks, BlockDepth = MeasureBlockDepth(blocks), Viewport = viewport
            };
        }

        internal RareMembers WithOrientedRowTextHeight(double? height) {
            var copy = (RareMembers)MemberwiseClone();
            copy.OrientedRowTextHeight = height;
            return copy;
        }
    }

    private static IReadOnlyList<PdfTextRun> SnapshotRuns(IEnumerable<PdfTextRun> runs) {
        PdfTextRun[] snapshot = runs.ToArray();
        if (Array.IndexOf(snapshot, null) >= 0) throw new ArgumentException("Table cell text runs cannot contain null entries.", nameof(runs));
        return snapshot.Length == 1 ? new SingleRunList(snapshot[0]) : Array.AsReadOnly(snapshot);
    }

    /// <summary>The runs of a cell with a single one, without an array and a wrapper around it.</summary>
    private sealed class SingleRunList : IReadOnlyList<PdfTextRun> {
        private readonly PdfTextRun _run;

        internal SingleRunList(PdfTextRun run) => _run = run;

        public int Count => 1;

        public PdfTextRun this[int index] => index == 0 ? _run : throw new ArgumentOutOfRangeException(nameof(index));

        public IEnumerator<PdfTextRun> GetEnumerator() { yield return _run; }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
