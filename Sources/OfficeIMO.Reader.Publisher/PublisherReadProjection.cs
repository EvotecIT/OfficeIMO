using OfficeIMO.Drawing;
using OfficeIMO.Publisher;

namespace OfficeIMO.Reader.Publisher;

internal sealed partial class PublisherReadProjection {
    private readonly PublisherDocument _source;
    private readonly string _path;
    private readonly ReaderOptions _settings;
    private readonly ReaderPublisherOptions _options;
    private readonly CancellationToken _token;
    private readonly List<OfficeDocumentBlock> _blocks = new();
    private readonly List<ReaderChunk> _chunks = new();
    private readonly List<OfficeDocumentAsset> _assets = new();
    private readonly List<OfficeDocumentDiagnostic> _diagnostics = new();
    private long _items, _characters;

    internal PublisherReadProjection(PublisherDocument source, string path, ReaderOptions settings,
        ReaderPublisherOptions options, CancellationToken token) {
        _source = source; _path = path; _settings = settings; _options = options; _token = token;
    }

    internal OfficeDocumentReadResult Build() {
        foreach (OfficeDiagnostic finding in _source.ReadReport.Diagnostics) {
            _diagnostics.Add(new OfficeDocumentDiagnostic {
                Code = finding.Code, Message = finding.Message, Source = finding.Format,
                Severity = finding.LossKind == OfficeConversionLossKind.None ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Content, Location = Location(),
                Attributes = new Dictionary<string, string> {
                    ["lossKind"] = finding.LossKind.ToString(), ["sourceLocation"] = finding.Location ?? string.Empty
                }
            });
        }
        _diagnostics.Add(new OfficeDocumentDiagnostic {
            Code = "PUB_READER_LAYOUT_OMITTED", Source = "OfficeIMO.Reader.Publisher",
            Message = "Reader retains complete stories once in publication story order and exposes mapped table grids. Page artwork, frame flow and typography remain in the Publisher model and are not reconstructed in this semantic projection.",
            Category = OfficeDocumentDiagnosticCategory.Content, Location = Location(),
            Attributes = new Dictionary<string, string> { ["lossKind"] = OfficeConversionLossKind.Omission.ToString() }
        });
        AddTables();
        foreach (PublisherTextStory story in _source.TextStories) AddStory(story);
        foreach (PublisherImage image in _source.ImageAssets) {
            Item();
            byte[]? payload = _options.IncludeAssetPayloads ? image.ToBytes() : null;
            var asset = new OfficeDocumentAsset {
                Id = "publisher-image-" + image.Id.ToString(CultureInfo.InvariantCulture), Kind = "image",
                SourceObjectId = image.Id.ToString(CultureInfo.InvariantCulture), MediaType = image.ContentType,
                Length = image.Length, PayloadBytes = payload,
                PayloadHash = payload != null && _settings.ComputeHashes ? OfficeDocumentAssetHash.ComputeSha256Hex(payload) : null,
                Location = Location("publisher-image-store")
            };
            _assets.Add(asset);
        }
        string[] warnings = _diagnostics.Where(diagnostic => diagnostic.Severity != OfficeDiagnosticSeverity.Information)
            .Select(diagnostic => diagnostic.Code + ": " + diagnostic.Message).ToArray();
        if (_chunks.Count == 0) {
            Item(); _chunks.Add(new ReaderChunk { Id = "publisher-diagnostics", Kind = ReaderInputKind.Publisher, Location = Location() });
        }
        _chunks[0].Warnings = warnings;
        return new OfficeDocumentReadResult {
            Kind = ReaderInputKind.Publisher, Source = new OfficeDocumentSource { Path = _path },
            CapabilitiesUsed = _source.HasNativeSource
                ? new[] { "officeimo.reader.publisher", "officeimo.publisher.native-recovery" }
                : new[] { "officeimo.reader.publisher" },
            Blocks = _blocks.ToArray(), Chunks = _chunks.ToArray(), Tables = _tables.ToArray(), Assets = _assets.ToArray(), Diagnostics = _diagnostics.ToArray(),
            Markdown = string.Concat(_chunks.Select(chunk => chunk.Markdown)),
            Pages = _source.Pages.Select((page, index) => new OfficeDocumentPage {
                Number = index + 1, Name = page.Name, Width = page.Width.ToPoints(), Height = page.Height.ToPoints(),
                Tables = _pageTables.TryGetValue(page.Id, out var tables) ? tables.ToArray() : Array.Empty<ReaderTable>(),
                Blocks = _pageTableBlocks.TryGetValue(page.Id, out var blocks) ? blocks.ToArray() : Array.Empty<OfficeDocumentBlock>(),
                Location = new ReaderLocation {
                    Path = _path, PageNumber = index + 1,
                    SourceBlockKind = page.HasNativeOrigin ? "publisher-page" : "publisher-authored-page"
                }
            }).ToArray()
        };
    }

    private void AddStory(PublisherTextStory story) {
        int offset = 0;
        string anchor = "publisher-story-" + story.Id.ToString(CultureInfo.InvariantCulture);
        _storyTables.TryGetValue(story.Id, out List<ReaderTable>? tables);
        OfficeDocumentBlock? tableBlock = null;
        int? chunkPage = null;
        if (tables != null) {
            Item();
            // Correlate the complete story with one native occurrence. Other
            // placements retain their own object anchors and structured grids.
            ReaderLocation location = Location("publisher-story-table", anchor, 0);
            location.LogicalOrder = _blocks.Count;
            location.PageNumber = tables[0].Location!.PageNumber;
            tableBlock = new OfficeDocumentBlock { Id = anchor + "-table", Kind = "table", Text = story.Text, Location = location };
            _blocks.Add(tableBlock);
            tables[0].Location!.BlockAnchor = location.BlockAnchor;
            foreach (ReaderTable table in tables) {
                table.Location!.LogicalOrder = location.LogicalOrder;
            }
            // Shared-story chunks must not supply another occurrence's page
            // when table traversal fills an unset native citation.
            chunkPage = tables.All(table => table.Location!.PageNumber == location.PageNumber) ? location.PageNumber : null;
            if (location.PageNumber.HasValue) {
                uint pageId = _source.Pages[location.PageNumber.Value - 1].Id;
                if (!_pageTableBlocks.TryGetValue(pageId, out var blocks)) _pageTableBlocks.Add(pageId, blocks = new());
                blocks.Add(tableBlock);
            }
        }
        // Labelled paragraphs that follow each other form one list; any other paragraph ends it.
        var lists = new ReaderListIdentitySequence(anchor + "-");
        for (int index = 0; index < story.Paragraphs.Count; index++) {
            _token.ThrowIfCancellationRequested();
            OfficeRichTextParagraph paragraph = story.Paragraphs[index];
            string body = string.Concat(paragraph.Runs.Select(run => run.Text));
            if (body.Length > story.Text.Length - offset || string.CompareOrdinal(story.Text, offset, body, 0, body.Length) != 0)
                throw new InvalidDataException("Publisher paragraph projection does not match its complete source story.");
            int length = body.Length;
            if (offset + length < story.Text.Length && story.Text[offset + length] == '\n') length++;
            string text = story.Text.Substring(offset, length);
            string id = anchor + "-p" + index.ToString("D4", CultureInfo.InvariantCulture);
            string? marker = paragraph.Label?.Run.Text;
            ReaderLocation blockLocation = Location("publisher-story-paragraph", anchor, index);
            blockLocation.LogicalOrder = tableBlock?.Location.LogicalOrder ?? _blocks.Count;
            blockLocation.PageNumber = tableBlock?.Location.PageNumber;
            if (marker == null) lists.Break();
            if (tableBlock == null) {
                Item();
                _blocks.Add(new OfficeDocumentBlock {
                    Id = id, Kind = marker == null ? "paragraph" : "list-item", Text = text, Marker = marker,
                    ListId = marker == null ? null : lists.Next(null),
                    Location = blockLocation
                });
            }
            // Leave room for a list marker and paragraph separator after literal escaping,
            // including character references that preserve source indentation.
            int maximum = Math.Max(1, (_settings.MaxChars - 3) / ReaderMarkdownEscaping.MaximumExpansion);
            IReadOnlyList<string> parts = DocumentReaderEngine.SplitAdapterProjection(text, maximum);
            if (parts.Count == 0) parts = new[] { string.Empty };
            for (int part = 0; part < parts.Count; part++) {
                Item();
                string markdown = (marker != null && part == 0 ? "- " : string.Empty)
                    + ReaderMarkdownEscaping.EscapeLiteral(parts[part], _token);
                if (part == parts.Count - 1) markdown += "\n";
                Characters((long)parts[part].Length + markdown.Length);
                var chunk = new ReaderChunk {
                    Id = id + "-" + part.ToString("D4", CultureInfo.InvariantCulture), Kind = ReaderInputKind.Publisher,
                    Text = parts[part], Markdown = markdown, ContinuesPreviousChunk = part > 0,
                    Location = Location("publisher-story-paragraph", id, index)
                };
                chunk.Location.BlockIndex = _chunks.Count;
                chunk.Location.LogicalOrder = blockLocation.LogicalOrder;
                chunk.Location.PageNumber = chunkPage;
                if (tables != null && index == 0 && part == 0) chunk.Tables = tables.ToArray();
                ReaderReadScope.Current?.Budget?.AddChunk(chunk);
                _chunks.Add(chunk);
            }
            offset += length;
        }
        if (offset != story.Text.Length) throw new InvalidDataException("Publisher Reader projection did not consume its complete source story.");
        if (tables != null && story.Paragraphs.Count == 0) {
            // A mapped empty table still needs a chunk for chunk-based table
            // extraction and export. It carries no invented paragraph text.
            Item();
            var chunk = new ReaderChunk {
                Id = anchor + "-table", Kind = ReaderInputKind.Publisher,
                Text = string.Empty, Markdown = string.Empty, Tables = tables.ToArray(),
                Location = Location("publisher-story-table", anchor, 0)
            };
            chunk.Location.BlockIndex = _chunks.Count;
            chunk.Location.LogicalOrder = tableBlock!.Location.LogicalOrder;
            chunk.Location.PageNumber = chunkPage;
            ReaderReadScope.Current?.Budget?.AddChunk(chunk);
            _chunks.Add(chunk);
        }
    }

    private void Item() {
        _token.ThrowIfCancellationRequested();
        if (++_items > _options.LoadOptions!.Limits.MaxItems)
            throw ReaderLimit.Document("MaxItems", _options.LoadOptions!.Limits.MaxItems, "Publisher Reader projection item limit exceeded.");
    }
    private ReaderLocation Location(string? kind = null, string? anchor = null, int? sourceIndex = null) => new() {
        Path = _path, SourceBlockKind = kind, BlockAnchor = anchor, SourceBlockIndex = sourceIndex
    };
}
