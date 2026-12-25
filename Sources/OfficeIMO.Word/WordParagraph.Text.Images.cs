using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    // The text projection supplies offsets that include page/column markers and retains source order at equal offsets.
    internal IReadOnlyList<(int Offset, WordImage Image)> GetPositionedImages() {
        var result = new List<(int Offset, WordImage Image)>();
        ObservePositionedContent((offset, image) => result.Add((offset, image)), observeNote: null);
        return result;
    }

    /// <summary>
    /// The text, pictures and footnote and endnote references of the run in their order. Each item holds one of them. The text
    /// a custom note mark consists of belongs to its reference and is left out. Without <paramref name="textBoxes"/> the
    /// content of the run's text boxes is left out too.
    /// </summary>
    internal IReadOnlyList<(string? Text, WordImage? Image, WordNoteMark? Note)> GetOrderedContent(bool textBoxes = true) {
        string text = textBoxes ? Text : TextBesideBoxes();
        var marks = new List<(int Offset, WordImage? Image, WordNoteMark? Note, int MarkLength)>();
        ObservePositionedContent((offset, image) => marks.Add((offset, image, null, 0)),
            (offset, note) => marks.Add((offset, null, note, 0)), (offset, length) => marks.Add((offset, null, null, length)), textBoxes);
        var result = new List<(string? Text, WordImage? Image, WordNoteMark? Note)>();
        int start = 0;
        foreach ((int offset, WordImage? image, WordNoteMark? note, int markLength) in marks) {
            if (offset > start) result.Add((text.Substring(start, offset - start), null, null));
            start = Math.Max(start, offset) + markLength;
            if (markLength == 0) result.Add((null, image, note));
        }
        if (start < text.Length) result.Add((text.Substring(start), null, null));
        return result;
    }

    private string TextBesideBoxes() {
        var builder = new StringBuilder();
        AppendVisibleText(builder, VisibleRunNode.IsNone ? InlineRunNode : VisibleRunNode, textBoxes: false);
        return builder.ToString();
    }

    private void ObservePositionedContent(Action<int, WordImage> observeImage, Action<int, WordNoteMark>? observeNote,
        Action<int, int>? observeCustomMark = null, bool textBoxes = true) {
        OfficeXmlNode content = VisibleRunNode.IsNone ? InlineRunNode : VisibleRunNode;
        if (content.IsNone) return;
        var images = new Dictionary<OfficeXmlNode, WordImage>();
        foreach (WordImage image in EnumerateImages()) images[image.OccurrenceNode] = image;
        bool hasNote = observeNote != null
            && (content.ModelDescendants("footnoteReference").Any() || content.ModelDescendants("endnoteReference").Any());
        if (images.Count == 0 && !hasNote) return;

        if (VisibleRunSourceChildren is { } sourceChildren && content != InlineRunNode) {
            var mapped = new Dictionary<OfficeXmlNode, WordImage>();
            foreach ((OfficeXmlNode source, OfficeXmlNode projected) in sourceChildren.Zip(content.Elements(), (original, copy) => (original, copy))) {
                IEnumerable<OfficeXmlNode> originalNodes = source.DescendantElements().Prepend(source);
                IEnumerable<OfficeXmlNode> projectedNodes = projected.DescendantElements().Prepend(projected);
                foreach ((OfficeXmlNode original, OfficeXmlNode copy) in originalNodes.Zip(projectedNodes, (a, b) => (a, b))) {
                    if (images.TryGetValue(original, out WordImage? image)) mapped[copy] = image;
                }
            }
            images = mapped;
        }

        OfficeXmlNode marked = default;
        AppendVisibleText(new StringBuilder(), content, observeElement: (element, offset) => {
            if (images.TryGetValue(element, out WordImage? image)) observeImage(offset, image);
            if (hasNote && (element.Is(W, "footnoteReference") || element.Is(W, "endnoteReference")) &&
                long.TryParse(element.Attribute(W, "id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id))
            {
                observeNote!(offset, new WordNoteMark(id, element.LocalName == "endnoteReference"));
                marked = WordNoteLabels.HasCustomMark(element) ? element : default;
            } else if (marked.Exists && element.Is(W, "t") && element.Parent == marked.Parent) {
                observeCustomMark?.Invoke(offset, ReadWordprocessingText(element).Length);
            }
        }, textBoxes: textBoxes);
    }
}

/// <summary>A footnote or endnote reference in a run, by the note's id.</summary>
internal readonly struct WordNoteMark {
    internal WordNoteMark(long id, bool isEndnote) {
        Id = id;
        IsEndnote = isEndnote;
    }

    internal long Id { get; }
    internal bool IsEndnote { get; }
}
