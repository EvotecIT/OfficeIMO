using OfficeIMO.Rtf;

namespace OfficeIMO.Reader.Rtf;

internal static partial class RtfReaderAdapter {
    /// <summary>Finds the place of pictures in the chunks, which number the blocks without those that they leave out.</summary>
    private sealed class RtfPicturePlaces {
        private readonly ILookup<int?, ReaderChunk> _chunks;
        private readonly Dictionary<int, (int Text, int Markdown, RtfReaderBlock Block)>? _combined;
        private readonly ReaderChunk[]? _all;

        /// <param name="chunks">The chunks of the document.</param>
        /// <param name="combined">The blocks that were combined into one, or null when every block has its own chunks.</param>
        internal RtfPicturePlaces(IReadOnlyList<ReaderChunk> chunks, IReadOnlyList<RtfReaderBlock>? combined) {
            _chunks = chunks.ToLookup(static chunk => chunk.Location.SourceBlockIndex);
            if (combined == null) return;
            _all = chunks.ToArray();
            _combined = new();
            int separator = Environment.NewLine.Length * 2, text = 0, markdown = 0;
            foreach (RtfReaderBlock block in combined) {
                if (!string.IsNullOrWhiteSpace(block.Text) && text > 0) text += separator;
                if (!string.IsNullOrWhiteSpace(block.Markdown ?? block.Text) && markdown > 0) markdown += separator;
                _combined[block.SourceBlockIndex] = (text, markdown, block);
                if (!string.IsNullOrWhiteSpace(block.Text)) text += block.Text.Length;
                if (!string.IsNullOrWhiteSpace(block.Markdown ?? block.Text)) markdown += (block.Markdown ?? block.Text).Length;
            }
        }

        /// <summary>The number of the current block among the chunks, or -1 when it has none.</summary>
        internal int ChunkBlock { get; set; } = -1;

        /// <summary>Places a picture at an offset in the text of the current block, or after it when the offset is -1.</summary>
        internal void Place(ReaderLocation picture, int offset, int length) {
            if (offset > length) offset = -1;
            if (offset >= 0) ReaderPicturePlace.SetBlock(picture, offset, length);
            if (ChunkBlock < 0) return;
            if (_combined == null) {
                ReaderPicturePlace.SetPart(picture, _chunks[ChunkBlock].ToArray(), offset);
                return;
            }
            if (_all!.Length == 0 || !_combined.TryGetValue(ChunkBlock, out (int Text, int Markdown, RtfReaderBlock Block) place)) return;
            string text = string.IsNullOrWhiteSpace(place.Block.Text) ? string.Empty : place.Block.Text, markdown = place.Block.Markdown ?? text;
            if (string.IsNullOrWhiteSpace(markdown)) markdown = string.Empty;
            bool isMapped = offset >= 0 && offset <= text.Length && markdown.EndsWith(text, StringComparison.Ordinal);
            if (!isMapped) offset = text.Length;
            if (_all.Length > 1) ReaderPicturePlace.SetPart(picture, _all, place.Text + offset);
            else ReaderPicturePlace.SetChunk(picture, _all[0], place.Text + offset, place.Markdown + markdown.Length - (isMapped ? text.Length - offset : 0));
        }
    }

    private static bool ContainsPicture(RtfParagraph paragraph) => paragraph.Inlines.Any(static inline =>
        inline is RtfImage or RtfObject { ResultImage: not null } || inline is RtfField field && ContainsPicture(field.Result));
}
