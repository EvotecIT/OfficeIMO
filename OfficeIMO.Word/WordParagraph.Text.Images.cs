using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Text;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    // The text projection supplies offsets that include page/column markers and retains source order at equal offsets.
    internal IReadOnlyList<(int Offset, WordImage Image)> GetPositionedImages() {
        var result = new List<(int Offset, WordImage Image)>();
        OfficeXmlNode content = !_ownedVisibleRun.IsNone ? _ownedVisibleRun :
            _visibleRun != null ? OfficeXmlNode.FromSdk(_visibleRun) : InlineRunNode;
        if (content.IsNone) return result;
        var images = new Dictionary<OfficeXmlNode, WordImage>();
        foreach (WordImage image in EnumerateImages()) images[image.OccurrenceNode] = image;
        if (images.Count == 0) return result;

        if (_visibleInlineChildren is { } sourceChildren && content != InlineRunNode) {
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

        AppendVisibleText(new StringBuilder(), content, observeElement: (element, offset) => {
            if (images.TryGetValue(element, out WordImage? image)) result.Add((offset, image));
        });
        return result;
    }
}
