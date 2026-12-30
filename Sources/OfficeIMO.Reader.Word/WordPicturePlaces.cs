using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Reader.Word;

/// <summary>Finds the paragraph or table that shows each picture of the body, and its place in the text of a paragraph.</summary>
internal sealed class WordPicturePlaces {
    private readonly List<(OfficeXmlNode Node, ReaderLocation Location)> _pictures = new();
    private readonly Dictionary<OfficeXmlNode, (ReaderChunk? Chunk, int Block)> _paragraphs = new();
    private readonly Dictionary<OfficeXmlNode, RunPlace> _runs = new();

    internal bool HasPictures => _pictures.Count > 0;

    internal void AddPicture(OfficeXmlNode node, ReaderLocation location) => _pictures.Add((node, location));

    /// <summary>Adds a paragraph of the body, or of a table cell, with the last chunk that holds its text.</summary>
    internal void AddParagraph(WordParagraphInfo paragraph, ReaderChunk? chunk, int block) {
        if (paragraph.Source.Exists) _paragraphs[paragraph.Source] = (chunk, block);
    }

    internal void AddRunPicture(OfficeXmlNode node, RunPlace place) => _runs[FindOccurrence(node)] = place;

    internal void Apply() {
        foreach ((OfficeXmlNode node, ReaderLocation location) in _pictures) {
            if (_runs.TryGetValue(FindOccurrence(node), out RunPlace place)) {
                location.SourceBlockIndex = place.Block;
                ReaderPicturePlace.SetChunk(location, place.Chunk, place.Text, place.Markdown);
                if (place.BlockOffset >= 0) ReaderPicturePlace.SetBlock(location, place.BlockOffset, place.BlockLength);
                continue;
            }
            // Pictures of shapes and text boxes stand in the paragraph that anchors these.
            for (OfficeXmlNode parent = node.Parent; parent.Exists; parent = parent.Parent) {
                if (!_paragraphs.TryGetValue(parent, out (ReaderChunk? Chunk, int Block) owner)) continue;
                location.SourceBlockIndex = owner.Block;
                location.BlockIndex = owner.Chunk?.Location.BlockIndex ?? 0;
                break;
            }
        }
    }

    private static OfficeXmlNode FindOccurrence(OfficeXmlNode node) {
        foreach (string name in new[] { "drawing", "pict", "object" }) {
            OfficeXmlNode occurrence = node.AncestorOrSelf(W, name);
            if (occurrence.Exists) return occurrence;
        }
        return node;
    }

    internal readonly record struct RunPlace(ReaderChunk Chunk, int Text, int Markdown, int Block, int BlockOffset, int BlockLength);
}
