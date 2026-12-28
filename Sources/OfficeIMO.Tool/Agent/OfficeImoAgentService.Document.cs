using System.Buffers.Binary;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using OfficeIMO.Reader;
using OfficeIMO.Tool.Commands.Reader;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    private static AgentInspectResult CreateDocumentInspectResult(
        AgentSourceRegistration source,
        OfficeDocumentReadResult document,
        int maxOutputCharacters) {
        return new AgentInspectResult {
            ContentSafety = AgentContentSafetySummary.FromDiagnostics(document.Diagnostics.Select(value => value.Code)),
            SourceId = source.SourceId,
            Path = source.Path,
            Kind = document.Kind.ToString(),
            Format = document.CapabilitiesUsed.FirstOrDefault(),
            LengthBytes = source.LengthBytes,
            Title = AgentJson.Limit(document.Source.Title, 256),
            Author = AgentJson.Limit(document.Source.Author, 256),
            Subject = AgentJson.Limit(document.Source.Subject, 256),
            Preview = AgentJson.Limit(CreatePreview(document), 480),
            ChunkCount = document.Chunks.Count,
            BlockCount = document.Blocks.Count,
            PageCount = document.Pages.Count,
            TableCount = document.Tables.Count,
            AssetCount = document.Assets.Count,
            MetadataCount = document.Metadata.Count,
            DiagnosticCount = document.Diagnostics.Count,
            Extraction = ReaderToolExtraction.FromDocument(document, Math.Max(100, maxOutputCharacters / 4)),
            Metadata = document.Metadata
                .Where(entry => !string.IsNullOrWhiteSpace(entry.Name))
                .Take(8)
                .Select(entry => new AgentMetadataSummary {
                    Name = AgentJson.Limit(entry.Name, 96),
                    Value = AgentJson.Limit(entry.Value, 192)
                })
                .ToList(),
            Diagnostics = document.Diagnostics
                .Take(5)
                .Select(diagnostic => MapDiagnostic(document, diagnostic))
                .ToList()
        };
    }

    private static AgentSearchResult SearchDocument(
        AgentSourceRegistration source,
        OfficeDocumentReadResult document,
        string query,
        int take,
        int cursor,
        CancellationToken cancellationToken) {
        int requested = checked(cursor + take + 1);
        OfficeDocumentSearchResult search = document.Search(
            query,
            new OfficeDocumentSearchOptions { MaxResults = requested, Mode = OfficeDocumentSearchMode.Ranked },
            cancellationToken);
        bool hasMore = search.Hits.Count > cursor + take;
        int? nextCursor = hasMore && cursor + take <= MaximumSearchCursor ? cursor + take : null;
        bool searchLimited = search.WorkLimitReached || (hasMore && !nextCursor.HasValue);
        OfficeDocumentSearchHit[] selected = search.Hits.Skip(cursor).Take(take).ToArray();
        var ordinals = new Dictionary<OfficeDocumentBlock, int>(ReferenceEqualityComparer.Instance);
        foreach (OfficeDocumentSearchHit hit in selected) ordinals.TryAdd(hit.Block, -1);
        int unresolved = ordinals.Count;
        for (int ordinal = 0; unresolved > 0 && ordinal < document.Blocks.Count; ordinal++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeDocumentBlock block = document.Blocks[ordinal];
            if (ordinals.TryGetValue(block, out int index) && index < 0) {
                ordinals[block] = ordinal;
                unresolved--;
            }
        }
        var hits = selected.Select(hit => new AgentSearchHit {
            Id = AgentOpaqueId.Encode("block-at", BlockBinding(source, hit.Block) + "|" +
                ordinals[hit.Block].ToString(CultureInfo.InvariantCulture) + "|" + hit.Block.Id),
            Title = AgentJson.Limit(
                hit.Block.Location.HeadingPath ?? hit.Block.Kind,
                160),
            Snippet = CreateSnippet(hit.Block.Text, hit.StartIndex, hit.Length, 280),
            Location = AgentDocumentLocation.From(document, hit.Block.Location, hit.Pages),
            MatchStart = hit.Length > 0 ? hit.StartIndex : null,
            MatchLength = hit.Length > 0 ? hit.Length : null,
            Score = hit.Score.HasValue ? Math.Round(hit.Score.Value, 4) : null,
            Pages = hit.Pages
                .Where(location => location.Number.HasValue)
                .Select(location => location.Number!.Value)
                .Distinct()
                .OrderBy(number => number)
                .ToArray()
        }).ToList();
        return new AgentSearchResult {
            ContentSafety = AgentContentSafetySummary.FromDiagnostics(document.Diagnostics.Select(value => value.Code)),
            SourceId = source.SourceId,
            Query = AgentJson.Limit(query, 256),
            Returned = hits.Count,
            NextCursor = nextCursor,
            Truncated = hasMore || searchLimited,
            SearchLimitReached = searchLimited ? true : null,
            Extraction = ReaderToolExtraction.FromDocument(document),
            Diagnostics = document.Diagnostics.Count == 0 ? null : document.Diagnostics.Take(5).Select(diagnostic => MapDiagnostic(document, diagnostic)).ToArray(),
            Results = hits
        };
    }

    private static AgentFetchResult FetchDocument(
        AgentSourceRegistration source,
        OfficeDocumentReadResult document,
        string kind,
        string value,
        string id,
        int cursor) {
        string content;
        string? title;
        string resultKind;
        AgentDocumentLocation? location;
        switch (kind) {
            case "block":
            case "block-at":
                OfficeDocumentBlock block = SelectBlock(source, document, kind, value);
                content = block.Text ?? string.Empty;
                title = block.Location.HeadingPath ?? block.Kind;
                resultKind = block.Kind;
                location = AgentDocumentLocation.From(document, block.Location, document.Locate(block));
                break;
            case "chunk":
                ReaderChunk chunk = SelectLegacyItem(document.Chunks, static candidate => candidate.Id, value, "chunk");
                content = chunk.Markdown ?? chunk.Text ?? string.Empty;
                title = chunk.Location.HeadingPath ?? chunk.Location.SourceBlockKind;
                resultKind = chunk.Kind.ToString();
                location = AgentDocumentLocation.From(document, chunk.Location);
                break;
            default:
                throw new AgentUsageException("The result id is not fetchable as document content.");
        }
        if (cursor > content.Length) {
            throw new AgentUsageException("Fetch cursor is beyond the available content.");
        }
        if (SplitsSurrogatePair(content, cursor)) {
            throw new AgentUsageException("Fetch cursor must not split a Unicode character. Use the returned nextCursor.");
        }
        return new AgentFetchResult {
            ContentSafety = AgentContentSafetySummary.FromDiagnostics(document.Diagnostics.Select(value => value.Code)),
            SourceId = source.SourceId,
            Id = id,
            Kind = resultKind,
            Title = AgentJson.Limit(title, 192),
            Content = content.Substring(cursor),
            ContentLength = content.Length,
            Location = location,
            Extraction = ReaderToolExtraction.FromDocument(document),
            Metadata = document.Metadata
                .Take(8)
                .Select(entry => new AgentMetadataSummary {
                    Name = AgentJson.Limit(entry.Name, 96),
                    Value = AgentJson.Limit(entry.Value, 192)
                })
                .ToList(),
            Diagnostics = document.Diagnostics.Take(5).Select(diagnostic => MapDiagnostic(document, diagnostic)).ToList()
        };
    }

    private static OfficeDocumentBlock SelectBlock(
        AgentSourceRegistration source, OfficeDocumentReadResult document, string kind, string value) {
        if (kind == "block") {
            return SelectLegacyItem(document.Blocks, static candidate => candidate.Id, value, "block");
        }

        string[] fields = value.Split('|', 3);
        if (fields.Length != 3 ||
            !int.TryParse(fields[1], NumberStyles.None, CultureInfo.InvariantCulture, out int ordinal) ||
            ordinal >= document.Blocks.Count) {
            throw new AgentUsageException("The result id does not match the current source block. Search the source again.");
        }

        OfficeDocumentBlock block = document.Blocks[ordinal];
        if (!string.Equals(fields[2], block.Id, StringComparison.Ordinal) ||
            !string.Equals(fields[0], BlockBinding(source, block), StringComparison.Ordinal)) {
            throw new AgentUsageException("The result id does not match the current source block. Search the source again.");
        }
        return block;
    }

    private static string BlockBinding(AgentSourceRegistration source, OfficeDocumentBlock block) {
        // The current source registration has already been checked. A later registration
        // may include changes elsewhere while preserving this block at the same location.
        using IncrementalHash hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        AppendField(source.Path);
        AppendField(block.Location.Path);
        AppendField(block.Text);
        return Convert.ToHexString(hash.GetHashAndReset())[..24];

        void AppendField(string? value) {
            Span<byte> length = stackalloc byte[sizeof(int)];
            BinaryPrimitives.WriteInt32LittleEndian(length, value?.Length ?? -1);
            hash.AppendData(length);
            hash.AppendData(MemoryMarshal.AsBytes(value.AsSpan()));
        }
    }

    private static T SelectLegacyItem<T>(IReadOnlyList<T> items, Func<T, string> getId, string value, string kind) {
        T[] matching = items.Where(item => string.Equals(getId(item), value, StringComparison.Ordinal)).Take(2).ToArray();
        return matching.Length switch {
            1 => matching[0],
            0 => throw new AgentUsageException("The requested " + kind + " no longer exists in the source."),
            _ => throw new AgentUsageException("The requested " + kind + " id is ambiguous. Search the source again.")
        };
    }

    private static string CreatePreview(OfficeDocumentReadResult document) {
        if (!string.IsNullOrWhiteSpace(document.Markdown)) return document.Markdown!;
        return string.Join(
            "\n\n",
            document.Chunks
                .Select(chunk => chunk.Markdown ?? chunk.Text)
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Take(3));
    }

    private static string CreateSnippet(string text, int start, int length, int maxCharacters) {
        if (string.IsNullOrEmpty(text)) return string.Empty;
        int context = Math.Max(0, (maxCharacters - length) / 2);
        int snippetStart = Math.Max(0, start - context);
        int snippetEnd = Math.Min(text.Length, start + length + context);
        string prefix = snippetStart > 0 ? "…" : string.Empty;
        string suffix = snippetEnd < text.Length ? "…" : string.Empty;
        return prefix + text.Substring(snippetStart, snippetEnd - snippetStart).Trim() + suffix;
    }

    private static AgentDiagnosticSummary MapDiagnostic(OfficeDocumentReadResult document, OfficeDocumentDiagnostic diagnostic) =>
        new() {
            Code = AgentJson.Limit(diagnostic.Code, 96),
            Severity = diagnostic.Severity.ToString(),
            Message = AgentJson.Limit(diagnostic.Message, 256),
            Location = AgentDocumentLocation.From(document, diagnostic.Location)
        };
}
