namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrEnrichmentExtensions {
    /// <summary>The parts of the chunks and blocks that recognized text was put into.</summary>
    internal sealed class SplitParts {
        internal Dictionary<ReaderChunk, List<(ReaderChunk Part, int TextStart, int TextEnd, int MarkdownStart, int MarkdownEnd)>> Chunks { get; } = new();
        internal List<(OfficeDocumentBlock Host, OfficeDocumentBlock Part, int Start, int End)> Blocks { get; } = new();

        internal void AddHost(ReaderChunk chunk) {
            if (!Chunks.ContainsKey(chunk)) Chunks.Add(chunk, new());
        }

        internal void AddPart(ReaderChunk chunk, ReaderChunk part, int textStart, int textEnd, int markdownStart, int markdownEnd) {
            AddHost(chunk);
            Chunks[chunk].Add((part, textStart, textEnd, markdownStart, markdownEnd));
        }
    }

    /// <summary>
    /// Moves the places of the pictures that are still to be recognized into the parts of the text around them, so that their
    /// text can be applied later. The candidates of the source document stay as they are.
    /// </summary>
    private static IReadOnlyList<OfficeDocumentOcrCandidate> MovePlaces(IReadOnlyList<OfficeDocumentOcrCandidate> candidates,
        IReadOnlyList<ReaderChunk>? chunks, SplitParts splits) {
        if (splits.Chunks.Count == 0 && splits.Blocks.Count == 0) return candidates.ToArray();
        var anchors = new AnchorIndex(AnchorChunks(chunks));
        var indexes = new HashSet<int?>(splits.Chunks.Keys.Select(static chunk => chunk.Location.BlockIndex));
        ILookup<int?, (OfficeDocumentBlock Host, OfficeDocumentBlock Part, int Start, int End)> blocks = splits.Blocks.ToLookup(static split => split.Host.Location.SourceBlockIndex);
        return candidates.Select(Move).ToArray();

        OfficeDocumentOcrCandidate Move(OfficeDocumentOcrCandidate candidate) {
            ReaderPicturePlace? outer = candidate.Location.PicturePlace;
            ReaderLocation location = outer?.Owner ?? candidate.Location;
            if (location.PicturePlace is not ReaderPicturePlace place) return candidate;
            ReaderPicturePlace moved = place.Copy();
            if (!MoveInChunk(location, place, moved) & !MoveInBlock(location, place, moved)) return candidate;
            ReaderLocation copy = CloneLocation(location);
            copy.PicturePlace = moved;
            if (outer!.Owner != null) {
                outer = outer.Copy();
                outer.Owner = copy;
                copy = CloneLocation(candidate.Location);
                copy.PicturePlace = outer;
            }
            return CopyCandidate(candidate, candidate.Order, copy);
        }

        bool MoveInChunk(ReaderLocation location, ReaderPicturePlace place, ReaderPicturePlace moved) {
            if (place.TextOffset < 0 || !indexes.Contains(location.BlockIndex)) return false;
            int host = FindHost(location, anchors, out bool precedes);
            if (host < 0 || precedes) return false;
            ReaderChunk chunk = anchors[host].Chunk!;
            if (!splits.Chunks.TryGetValue(chunk, out var parts) || place.TextLength != chunk.Text.Length || place.MarkdownLength != (chunk.Markdown?.Length ?? 0)) return false;
            if (parts.Count == 0) {
                // The recognized text stands behind the chunk and could be taken for it.
                moved.MoveTo(chunk, place.TextOffset, place.MarkdownOffset);
                return true;
            }
            int index = parts.FindIndex(part => place.IsPageEnd ? place.MarkdownOffset <= part.MarkdownEnd : place.TextOffset <= part.TextEnd);
            (ReaderChunk target, int textStart, _, int markdownStart, _) = parts[index < 0 ? parts.Count - 1 : index];
            moved.MoveTo(target, MoveOffset(chunk.Text, place.TextOffset, textStart, target.Text.Length),
                MoveOffset(chunk.Markdown ?? string.Empty, place.MarkdownOffset, markdownStart, target.Markdown?.Length ?? 0));
            return true;
        }

        bool MoveInBlock(ReaderLocation location, ReaderPicturePlace place, ReaderPicturePlace moved) {
            if (place.BlockOffset < 0) return false;
            var parts = blocks[location.SourceBlockIndex].Where(split => split.Host.Text.Length == place.BlockLength && (place.BlockId == null || place.BlockId == split.Host.Id)
                && IsSamePath(location, split.Host.Location) && IsSameContainer(location, split.Host.Location)).ToList();
            if (parts.Count == 0) return false;
            int index = parts.FindIndex(split => place.BlockOffset <= split.End);
            var part = parts[index < 0 ? parts.Count - 1 : index];
            moved.MoveTo(part.Part, MoveOffset(part.Host.Text, place.BlockOffset, part.Start, part.Part.Text.Length));
            return true;
        }
    }

    /// <summary>
    /// Numbers the candidates when none of them is recognized yet, so that text applied later can be put before or after the text
    /// of the other pictures. The candidates of the source document stay as they are.
    /// </summary>
    private static IReadOnlyList<OfficeDocumentOcrCandidate> NumberCandidates(IReadOnlyList<OfficeDocumentOcrCandidate> candidates) =>
        candidates.Any(static candidate => candidate.Order != null) ? candidates
            : candidates.Select(static (candidate, index) => CopyCandidate(candidate, index, candidate.Location)).ToArray();

    private static OfficeDocumentOcrCandidate CopyCandidate(OfficeDocumentOcrCandidate candidate, int? order, ReaderLocation location) => new() {
        Id = candidate.Id, Kind = candidate.Kind, Order = order, Reason = candidate.Reason, Confidence = candidate.Confidence, AssetId = candidate.AssetId, ShownOrientation = candidate.ShownOrientation,
        ImageCount = candidate.ImageCount, TextBlockCount = candidate.TextBlockCount, Region = candidate.Region, Location = location
    };

    /// <summary>Counts an offset from the start of a part, whose surrounding spaces were removed.</summary>
    private static int MoveOffset(string text, int offset, int start, int length) {
        while (start < text.Length && char.IsWhiteSpace(text[start])) start++;
        return Math.Max(0, Math.Min(length, offset - start));
    }
}
