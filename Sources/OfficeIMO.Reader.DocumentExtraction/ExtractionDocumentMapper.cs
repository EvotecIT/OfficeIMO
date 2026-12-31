using System.Globalization;
using System.Text;
using Microsoft.Extensions.AI;
using Microsoft.Extensions.Documents;

namespace OfficeIMO.Reader.DocumentExtraction;

/// <summary>Projects one OfficeIMO read result onto the shared extraction document model.</summary>
internal sealed partial class ExtractionDocumentMapper {
    private const string ColumnHeaderRole = "columnHeader";
    private const string ListItemRole = "listItem";

    private readonly OfficeDocumentReadResult _result;
    private readonly OfficeIMODocumentExtractionOptions _options;
    private readonly CancellationToken _cancellationToken;
    private readonly ExtractionDocument _document;
    private readonly bool _hasPdfGeometry;
    private readonly string? _memberPath;
    private readonly string _framePrefix;
    private readonly HashSet<string> _nestedPaths;
    private readonly HashSet<AttachmentSummary> _nestedAttachmentSummaries = new();
    private readonly HashSet<NestedImage> _nestedImages = new();
    private readonly Dictionary<string, ExtractionDocumentSourcePage> _frames = new(StringComparer.Ordinal);
    private readonly Dictionary<string, OfficeDocumentPage> _pagesByKey = new(StringComparer.Ordinal);
    private readonly List<(int Level, ExtractionDocumentSection Section)> _headings = new();
    private readonly Dictionary<string, OfficeDocumentBlock> _ocrTextByAssetId = new(StringComparer.Ordinal);
    private readonly HashSet<string> _consumedOcrBlockIds = new(StringComparer.Ordinal);
    // The last source line of the tables with an anchor, where the reader counts lines.
    private readonly Dictionary<string, int?> _tableAnchors = new(StringComparer.Ordinal);
    private readonly HashSet<string> _tableSignatures = new(StringComparer.Ordinal);
    private readonly Dictionary<ReaderChunkPart, OfficeDocumentContentItem> _tablesOfParts = new();
    private readonly HashSet<ReaderTable> _tablesInParts = new();
    private readonly HashSet<ReaderTable> _duplicateTables = new();
    private readonly Dictionary<OfficeDocumentBlock, OfficeDocumentAsset> _imagesForBlocks = new();
    private readonly List<(int Level, ExtractionDocumentSection Section, string? ListId)> _lists = new();
    private readonly Dictionary<(string Path, int SourceBlock), List<OfficeDocumentLink>> _linksByBlock = new();
    private readonly HashSet<OfficeDocumentLink> _attachedLinks = new();
    private readonly HashSet<string> _blockAnchors = new(StringComparer.Ordinal);
    private ExtractionDocumentSection? _preamble;

    private ExtractionDocumentMapper(
        OfficeDocumentReadResult result,
        string identifier,
        OfficeIMODocumentExtractionOptions options,
        CancellationToken cancellationToken,
        string? memberPath = null,
        string framePrefix = "") {
        _result = result;
        _options = options;
        _cancellationToken = cancellationToken;
        _hasPdfGeometry = result.Kind == ReaderInputKind.Pdf;
        _memberPath = memberPath;
        _framePrefix = framePrefix;
        _nestedPaths = CollectNestedPaths();
        _document = new ExtractionDocument(identifier, null) { RawRepresentation = result };
    }

    internal static ExtractionDocument Map(
        OfficeDocumentReadResult result,
        string identifier,
        OfficeIMODocumentExtractionOptions? options,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(result);
        ArgumentNullException.ThrowIfNull(identifier);
        var mapper = new ExtractionDocumentMapper(result, identifier, options ?? new OfficeIMODocumentExtractionOptions(), cancellationToken);
        ExtractionDocument document = mapper.Build();
        mapper.AddNestedDocuments(identifier);
        cancellationToken.ThrowIfCancellationRequested();
        return document;
    }

    private ExtractionDocument Build() {
        AddMetadata();
        AddPageFrames();
        IndexOcrText();
        IndexLinks();

        // Containers also flatten their members into the parent chunks. Use the rich member projection once.
        List<OfficeDocumentContentItem> content = _result.EnumerateContent()
            .Where(item => !IsFlattenedNestedContent(item))
            .ToList();
        IndexTables(content);
        List<OfficeDocumentAsset>?[] imagesAfter = PlaceImages(content, out List<OfficeDocumentAsset> unplacedImages);
        for (int i = 0; i < content.Count; i++) {
            _cancellationToken.ThrowIfCancellationRequested();
            AddContent(content[i]);
            if (imagesAfter[i] is { } images) {
                foreach (OfficeDocumentAsset asset in images) AddImage(asset, CurrentSection());
            }
        }
        if (unplacedImages.Count > 0) {
            // Images without a source position must not look as if they belong to the last heading.
            var trailing = new ExtractionDocumentSection(null);
            _document.Sections.Add(trailing);
            foreach (OfficeDocumentAsset asset in unplacedImages) AddImage(asset, trailing);
        }
        return _document;
    }

    private void AddMetadata() {
        Dictionary<string, object?> metadata = _document.Metadata;
        OfficeDocumentSource source = _result.Source;
        SetIfPresent(metadata, "title", source.Title);
        SetIfPresent(metadata, "author", source.Author);
        SetIfPresent(metadata, "subject", source.Subject);
        SetIfPresent(metadata, "keywords", source.Keywords);
        metadata[OfficeIMOExtractionPropertyNames.InputKind] = _result.Kind.ToString();
        SetIfPresent(metadata, OfficeIMOExtractionPropertyNames.SourceHash, source.SourceHash);

        foreach (OfficeDocumentMetadataEntry entry in _result.Metadata) {
            if (string.IsNullOrWhiteSpace(entry.Name) || entry.Value == null) continue;
            string key = string.IsNullOrWhiteSpace(entry.Category) ? entry.Name : entry.Category + "." + entry.Name;
            if (!metadata.ContainsKey(key)) metadata[key] = entry.Value;
        }

        List<Dictionary<string, object?>> links = _result.Links.Select(DescribeLink).ToList();
        if (links.Count > 0) metadata[OfficeIMOExtractionPropertyNames.Links] = links;
        List<Dictionary<string, object?>> forms = _result.Forms.Select(DescribeFormField).ToList();
        if (forms.Count > 0) metadata[OfficeIMOExtractionPropertyNames.FormFields] = forms;
        List<Dictionary<string, object?>> diagnostics = _result.Diagnostics.Select(DescribeDiagnostic).ToList();
        if (diagnostics.Count > 0) metadata[OfficeIMOExtractionPropertyNames.Diagnostics] = diagnostics;
    }

    private void AddPageFrames() {
        // Pages are added up front, in source order, so blank pages remain visible as frames.
        // Slides and sheets are pages too; keying them by their own location gives each one frame.
        foreach (OfficeDocumentPage page in _result.Pages) {
            if (IsNestedPath(page.Location?.Path)) continue;
            int? number = null;
            string? key = page.Location == null ? null : FrameKey(page.Location, out number);
            if (key == null && page.Number is int pageNumber && pageNumber > 0) {
                key = PageKey(pageNumber);
                number = pageNumber;
            }
            if (key == null || _pagesByKey.ContainsKey(key)) continue;
            _pagesByKey[key] = page;
            GetOrAddFrame(key, number);
        }
    }

    private void IndexLinks() {
        foreach (OfficeDocumentLink link in _result.Links) {
            if (link.Location.SourceBlockIndex is not int sourceBlock || string.IsNullOrEmpty(link.Text)) continue;
            var key = (link.Location.Path ?? string.Empty, sourceBlock);
            if (!_linksByBlock.TryGetValue(key, out List<OfficeDocumentLink>? links)) _linksByBlock[key] = links = new List<OfficeDocumentLink>();
            links.Add(link);
        }
    }

    private void IndexTables(List<OfficeDocumentContentItem> content) {
        Dictionary<string, List<string?>> anchoredContainers = new(StringComparer.Ordinal);
        foreach (OfficeDocumentContentItem item in content) {
            ReaderLocation? location = ItemLocation(item);
            if (item.Table != null) _tableSignatures.Add(TableSignature(item.Table));
            if (item.Block != null && location?.BlockAnchor is { Length: > 0 } blockAnchor) _blockAnchors.Add(blockAnchor);
            if (item.Table != null && location?.BlockAnchor is { Length: > 0 } anchor) {
                _tableAnchors[anchor] = _tableAnchors.TryGetValue(anchor, out int? end) && !(location.EndLine > end) ? end : location.EndLine;
                string signature = TableSignature(item.Table);
                if (!anchoredContainers.TryGetValue(signature, out List<string?>? containers)) {
                    anchoredContainers[signature] = containers = new List<string?>();
                }
                containers.Add(ContainerKey(location));
            }
        }
        // A table can reach the traversal twice: from the document and as an unanchored projection of a text chunk.
        // Drop the unanchored copy only when it can be the same occurrence: same cells, and no conflicting container.
        // An identical table on another page or in another file is a separate table and stays.
        foreach (OfficeDocumentContentItem item in content) {
            ReaderLocation? location = ItemLocation(item);
            if (item.Table == null || !string.IsNullOrEmpty(location?.BlockAnchor)) continue;
            if (!anchoredContainers.TryGetValue(TableSignature(item.Table), out List<string?>? containers)) continue;
            string? container = ContainerKey(location);
            if (container == null || containers.Any(anchored => anchored == null || anchored == container)) {
                _duplicateTables.Add(item.Table);
            }
        }
        IndexTablesOfParts(content);
    }

    private static string? ContainerKey(ReaderLocation? location) {
        if (location == null) return null;
        string? frame = FrameKey(location, out _);
        if (frame == null && string.IsNullOrEmpty(location.Path)) return null;
        return (location.Path ?? string.Empty) + "\u001f" + (frame ?? string.Empty);
    }

    private static string TableSignature(ReaderTable table) {
        var builder = new StringBuilder();
        foreach (string column in table.Columns) builder.Append(column).Append('\u001f');
        foreach (IReadOnlyList<string> row in table.Rows) {
            builder.Append('\u001e');
            if (row == null) continue;
            foreach (string cell in row) builder.Append(cell).Append('\u001f');
        }
        return builder.ToString();
    }

    private void IndexOcrText() {
        if (_result.OcrCandidates.Count == 0) return;
        Dictionary<string, OfficeDocumentBlock> recognized = new(StringComparer.Ordinal);
        foreach (OfficeDocumentBlock block in _result.EnumerateBlocks()) {
            if (block.Recognition != null && !string.IsNullOrEmpty(block.Id) && !recognized.ContainsKey(block.Id)) recognized[block.Id] = block;
        }
        foreach (OfficeDocumentOcrCandidate candidate in _result.OcrCandidates) {
            if (string.IsNullOrEmpty(candidate.AssetId) || string.IsNullOrEmpty(candidate.Id)) continue;
            if (recognized.TryGetValue(candidate.Id + "-block", out OfficeDocumentBlock? block) && !_ocrTextByAssetId.ContainsKey(candidate.AssetId!)) {
                _ocrTextByAssetId[candidate.AssetId!] = block;
            }
        }
    }

    private void AddContent(OfficeDocumentContentItem item) {
        if (item.Table != null) {
            if (!_tablesInParts.Contains(item.Table)) AddTable(item.Table, item.Location);
        } else if (PartsOf(item) is { } parts) {
            AddParts(item, parts);
        } else if (item.Block != null) {
            AddBlock(item.Block, item.Location ?? item.Block.Location);
        } else if (item.Chunk != null && WithoutTables(item.Chunk.Text, item.Chunk) is { } chunkText && !string.IsNullOrWhiteSpace(chunkText)) {
            var payload = new TextContent(chunkText) { RawRepresentation = item.Chunk };
            var element = new ExtractionDocumentTextElement(payload, null);
            AddLocationProperties(payload, item.Location ?? item.Chunk.Location);
            AddSources(element.Sources, item.Location ?? item.Chunk.Location, null);
            CurrentSection().Elements.Add(element);
        }
    }

    private void AddBlock(OfficeDocumentBlock block, ReaderLocation location) {
        // OCR text that belongs to an image is written to that image element instead.
        if (!string.IsNullOrEmpty(block.Id) && _consumedOcrBlockIds.Contains(block.Id)) return;
        string kind = block.Kind ?? string.Empty;
        if (_imagesForBlocks.TryGetValue(block, out OfficeDocumentAsset? pairedImage)) {
            AddImage(pairedImage, CurrentSection(), location, block.Text);
            return;
        }
        string? role = MapRole(kind);
        bool isListItem = role == ListItemRole;
        if (string.IsNullOrWhiteSpace(block.Text)) {
            // An empty paragraph between list items still separates them into two lists.
            if (!isListItem) _lists.Clear();
            return;
        }
        // A block that shares a table's anchor is that table's text projection (a Word table block, a worksheet
        // block); the structured table is emitted instead. A block that ends after the table holds more text.
        if (!string.IsNullOrEmpty(location.BlockAnchor) && _tableAnchors.TryGetValue(location.BlockAnchor!, out int? tableEnd)
            && !(location.EndLine > tableEnd)) return;
        string ownText = WithoutTables(block.Text, block.ChunkProjection);
        if (string.IsNullOrWhiteSpace(ownText)) return;
        if (SplitMarkdownHeading(block, ownText) is { } heading) {
            AddTextBlock(heading.Block, location, "heading", heading.Block.Text);
            if (heading.Remainder.Length > 0) AddTextBlock(block, location, null, heading.Remainder);
            return;
        }
        // What is left beside a table is not a table.
        AddTextBlock(block, location, role == "table" && ownText.Length != block.Text.Length ? null : role, ownText);
    }

    private void AddTextBlock(OfficeDocumentBlock block, ReaderLocation location, string? role, string ownText) {
        string kind = block.Kind ?? string.Empty;
        bool isListItem = role == ListItemRole;
        // The marker is part of the item text so numbering stays visible to consumers that read text only.
        string text = isListItem && !string.IsNullOrEmpty(block.Marker) && !StartsWithMarker(ownText, block.Marker!)
            ? block.Marker + " " + ownText
            : ownText;
        var payload = new TextContent(text) { RawRepresentation = block };
        var element = new ExtractionDocumentTextElement(payload, role);
        AddProperty(payload, OfficeIMOExtractionPropertyNames.BlockKind, kind);
        if (!string.IsNullOrEmpty(block.Id)) AddProperty(payload, OfficeIMOExtractionPropertyNames.BlockId, block.Id);
        AddLocationProperties(payload, location);
        AddSources(element.Sources, location, block.Region);
        AddLinkAnnotations(payload, location);

        if (role == "heading") {
            int level = block.Level is int value && value > 0 ? value : 1;
            element.HeadingLevel = level;
            StartSection(level).Elements.Add(element);
            return;
        }

        if (isListItem) {
            if (block.Level is int listLevel) AddProperty(payload, OfficeIMOExtractionPropertyNames.ListLevel, listLevel);
            if (!string.IsNullOrEmpty(block.Marker)) AddProperty(payload, OfficeIMOExtractionPropertyNames.ListMarker, block.Marker);
            if (block.ListIndex is int listIndex) AddProperty(payload, OfficeIMOExtractionPropertyNames.ListIndex, listIndex);
            ListSection(block.Level, block.ListId).Elements.Add(element);
            return;
        }

        CurrentSection().Elements.Add(element);
    }

    // "1. Run" already carries the marker "1."; "1.5 liters" does not, so the marker must be followed by whitespace.
    private static bool StartsWithMarker(string text, string marker) =>
        text.StartsWith(marker, StringComparison.Ordinal) && (text.Length == marker.Length || char.IsWhiteSpace(text[marker.Length]));

    /// <summary>
    /// Consecutive list items form one list section inside the current section. A deeper level opens a child section
    /// after the items before it, so the nesting is visible to consumers that only know sections. When the reader
    /// identifies lists, an item of another list at the same level starts a new list section instead of joining the
    /// open one; items without an identity are grouped by level only.
    /// </summary>
    private ExtractionDocumentSection ListSection(int? level, string? listId) {
        if (listId != null) {
            // An item of an open list returns to it and closes the lists nested below it.
            for (int index = _lists.Count - 1; index >= 0; index--) {
                if (!string.Equals(_lists[index].ListId, listId, StringComparison.Ordinal)) continue;
                _lists.RemoveRange(index + 1, _lists.Count - index - 1);
                // A shallower item of the root list rebases it, as it does for items without an identity.
                if (index == 0 && level is int rootLevel && rootLevel < _lists[0].Level)
                    _lists[0] = (rootLevel, _lists[0].Section, _lists[0].ListId);
                return _lists[index].Section;
            }
        }
        if (_lists.Count > 0) {
            int itemLevel = level ?? _lists[_lists.Count - 1].Level;
            // Each open section remembers the level that opened it: a shallower item closes the deeper sections, an
            // item at the same level stays a sibling, and a deeper one opens a single child however many levels it
            // skips. The list itself is rebased when an item is shallower than the list's first one.
            while (_lists.Count > 1 && _lists[_lists.Count - 1].Level > itemLevel) _lists.RemoveAt(_lists.Count - 1);
            (int Level, ExtractionDocumentSection Section, string? ListId) open = _lists[_lists.Count - 1];
            if (listId != null && open.ListId != null && itemLevel <= open.Level) {
                // Another list where an identified one is open: the open list ends here.
                _lists.RemoveAt(_lists.Count - 1);
                if (_lists.Count > 0) return OpenNestedList(itemLevel, listId);
            } else {
                if (_lists.Count == 1 && itemLevel < open.Level) _lists[0] = (itemLevel, open.Section, open.ListId);
                if (itemLevel > open.Level) return OpenNestedList(itemLevel, listId);
                return open.Section;
            }
        }
        var list = new ExtractionDocumentSection(null);
        CurrentSection().Elements.Add(list);
        // Readers count list levels from zero or one; the first item of a list sets the level of the list itself.
        _lists.Add((level ?? 0, list, listId));
        return list;
    }

    private ExtractionDocumentSection OpenNestedList(int level, string? listId) {
        var child = new ExtractionDocumentSection(null);
        _lists[_lists.Count - 1].Section.Elements.Add(child);
        _lists.Add((level, child, listId));
        return child;
    }

    /// <summary>
    /// Attaches the hyperlinks a reader reported for this block to the matching text, as annotations with a text span.
    /// A link belongs to a block when both come from the same source block and, where the reader names the owning
    /// paragraph in the link's anchor, the same paragraph. Readers report link text but not its offset, so a link is
    /// attached only when its text identifies the span: the links with that text and its occurrences (outside longer
    /// links already placed) must match one to one. Other links stay in the document-level list only.
    /// </summary>
    private void AddLinkAnnotations(TextContent payload, ReaderLocation location) {
        if (location.SourceBlockIndex is not int sourceBlock) return;
        if (!_linksByBlock.TryGetValue((location.Path ?? string.Empty, sourceBlock), out List<OfficeDocumentLink>? links)) return;
        List<OfficeDocumentLink> candidates = links
            .Where(link => !_attachedLinks.Contains(link) && SameContainer(location, link.Location) && OwnedBy(link, location))
            .ToList();
        if (candidates.Count == 0) return;

        string text = payload.Text;
        var claimed = new List<(int Start, int End)>();
        var starts = new Dictionary<OfficeDocumentLink, int>();
        foreach (IGrouping<string, OfficeDocumentLink> group in candidates.GroupBy(link => link.Text!, StringComparer.Ordinal)
                     .OrderByDescending(group => group.Key.Length)) {
            List<int> occurrences = new();
            bool straddles = false;
            for (int index = text.IndexOf(group.Key, StringComparison.Ordinal); index >= 0;
                 index = text.IndexOf(group.Key, index + group.Key.Length, StringComparison.Ordinal)) {
                int end = index + group.Key.Length;
                // Links do not nest, so an occurrence inside a placed link is not this link. One that only partly
                // overlaps a placed link could be either, so the text no longer identifies the span.
                if (claimed.Any(span => index >= span.Start && end <= span.End)) continue;
                if (claimed.Any(span => index < span.End && span.Start < end)) straddles = true;
                occurrences.Add(index);
            }
            List<OfficeDocumentLink> sameText = group.ToList();
            if (straddles || occurrences.Count != sameText.Count) continue;
            for (int i = 0; i < sameText.Count; i++) {
                starts[sameText[i]] = occurrences[i];
                claimed.Add((occurrences[i], occurrences[i] + group.Key.Length));
            }
        }

        foreach (OfficeDocumentLink link in candidates) {
            if (!starts.TryGetValue(link, out int start)) continue;
            var annotation = new AIAnnotation {
                AnnotatedRegions = new List<AnnotatedRegion> { new TextSpanAnnotatedRegion { StartIndex = start, EndIndex = start + link.Text!.Length } },
                AdditionalProperties = new AdditionalPropertiesDictionary { ["kind"] = "link" },
                RawRepresentation = link
            };
            if (!string.IsNullOrWhiteSpace(link.Uri)) annotation.AdditionalProperties["uri"] = link.Uri;
            if (!string.IsNullOrWhiteSpace(link.DestinationName)) annotation.AdditionalProperties[OfficeIMOExtractionPropertyNames.LinkDestinationName] = link.DestinationName;
            if (link.DestinationPageNumber is int destinationPage) annotation.AdditionalProperties[OfficeIMOExtractionPropertyNames.LinkDestinationPage] = destinationPage;
            (payload.Annotations ??= new List<AIAnnotation>()).Add(annotation);
            _attachedLinks.Add(link);
        }
    }

    // Word and PowerPoint name a link "<paragraph anchor>-link-<run>"; OpenDocument gives a link its paragraph's anchor,
    // which names the story (none for the body, "styles.xml#<page>/header" for a header). Source block indexes restart
    // per story and one PowerPoint shape holds several paragraphs, so when the link names a block, it must be this one.
    private bool OwnedBy(OfficeDocumentLink link, ReaderLocation location) {
        string? anchor = link.Location.BlockAnchor;
        int separator = anchor?.LastIndexOf("-link-", StringComparison.Ordinal) ?? -1;
        string? owner = separator > 0 ? anchor!.Substring(0, separator) : anchor;
        if (string.IsNullOrEmpty(owner)) return string.IsNullOrEmpty(location.BlockAnchor);
        return !_blockAnchors.Contains(owner!) || string.Equals(owner, location.BlockAnchor, StringComparison.Ordinal);
    }

    private void AddTable(ReaderTable table, ReaderLocation? location) {
        if (_duplicateTables.Contains(table)) return;
        // Readers name the columns themselves when the source has no header row; those names are not headers.
        bool hasHeader = HasHeader(table);
        int headerRows = hasHeader ? 1 : 0;
        int columnCount = table.Columns.Count;
        foreach (IReadOnlyList<string> row in table.Rows) columnCount = Math.Max(columnCount, row?.Count ?? 0);
        int rowCount = headerRows + table.Rows.Count;
        if (rowCount == 0 || columnCount == 0) return;
        if ((long)rowCount * columnCount > _options.MaxTableCells) {
            AddOversizedTable(table, location, rowCount, columnCount);
            return;
        }

        // A structural table has no text payload of its own; a bare AIContent carries its properties and native table.
        var payload = new AIContent { RawRepresentation = table };
        var element = new ExtractionDocumentTableElement(payload, rowCount, columnCount);
        AddTableProperties(payload, table);
        ReaderLocation effective = location ?? table.Location ?? new ReaderLocation();
        AddLocationProperties(payload, effective);
        AddSources(element.Sources, effective, TableRegion(table));

        // The positions a merged cell covers belong to it and get no cell of their own.
        var taken = new HashSet<(int Row, int Column)>();
        foreach (ReaderTableMergedCell merged in ReaderTableMergedCells.Validate(table)) {
            if (merged.RowIndex < 0 && !hasHeader) continue;
            IReadOnlyList<string>? cells = merged.RowIndex < 0 ? table.Columns : table.Rows[merged.RowIndex];
            string? text = cells != null && merged.ColumnIndex < cells.Count ? cells[merged.ColumnIndex] : null;
            if (merged.RowIndex < 0 && merged.ColumnIndex < table.Columns.Count && table.HasGeneratedName(merged.ColumnIndex)) text = null;
            element.Cells[headerRows + merged.RowIndex, merged.ColumnIndex] =
                CreateCell(text, merged.RowIndex < 0 ? ColumnHeaderRole : null, merged.RowSpan, merged.ColumnSpan);
            for (int row = 0; row < merged.RowSpan; row++) {
                for (int column = 0; column < merged.ColumnSpan; column++) taken.Add((headerRows + merged.RowIndex + row, merged.ColumnIndex + column));
            }
        }
        for (int column = 0; hasHeader && column < table.Columns.Count; column++) {
            string name = table.Columns[column];
            if (!taken.Contains((0, column))) {
                element.Cells[0, column] = CreateCell(table.HasGeneratedName(column) ? null : name, ColumnHeaderRole);
            }
        }
        for (int row = 0; row < table.Rows.Count; row++) {
            _cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<string>? cells = table.Rows[row];
            if (cells == null) continue;
            for (int column = 0; column < cells.Count; column++) {
                if (!taken.Contains((headerRows + row, column))) {
                    element.Cells[headerRows + row, column] = CreateCell(cells[column], null);
                }
            }
        }

        CurrentSection().Elements.Add(element);
    }

    /// <summary>
    /// The shared table element allocates its full grid, so a table above the cell limit (for example one very wide
    /// row) is kept as tab-separated text instead, with every populated cell and a flag saying why.
    /// </summary>
    private void AddOversizedTable(ReaderTable table, ReaderLocation? location, int rowCount, int columnCount) {
        var builder = new StringBuilder();
        bool hasHeader = HasHeader(table);
        if (hasHeader) builder.Append(string.Join("\t", table.Columns.Select((name, column) => table.HasGeneratedName(column) ? string.Empty : name)));
        bool rowEmitted = hasHeader;
        foreach (IReadOnlyList<string> row in table.Rows) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (rowEmitted) builder.Append('\n');
            if (row != null) builder.Append(string.Join("\t", row));
            rowEmitted = true;
        }
        var payload = new TextContent(builder.ToString()) { RawRepresentation = table };
        var element = new ExtractionDocumentTextElement(payload, "table");
        AddProperty(payload, OfficeIMOExtractionPropertyNames.TableGridLimitExceeded, true);
        AddProperty(payload, OfficeIMOExtractionPropertyNames.TableRowCount, rowCount);
        AddProperty(payload, OfficeIMOExtractionPropertyNames.TableColumnCount, columnCount);
        AddTableProperties(payload, table);
        ReaderLocation effective = location ?? table.Location ?? new ReaderLocation();
        AddLocationProperties(payload, effective);
        AddSources(element.Sources, effective, TableRegion(table));
        CurrentSection().Elements.Add(element);
    }

    private static void AddTableProperties(AIContent payload, ReaderTable table) {
        if (!string.IsNullOrWhiteSpace(table.Title)) AddProperty(payload, OfficeIMOExtractionPropertyNames.TableTitle, table.Title);
        if (!string.IsNullOrWhiteSpace(table.Kind)) AddProperty(payload, OfficeIMOExtractionPropertyNames.TableKind, table.Kind);
        if (table.Truncated) {
            AddProperty(payload, OfficeIMOExtractionPropertyNames.TableTruncated, true);
            AddProperty(payload, OfficeIMOExtractionPropertyNames.TableTotalRowCount, table.TotalRowCount);
        }
    }

    private static bool HasHeader(ReaderTable table) {
        for (int column = 0; column < table.Columns.Count; column++) {
            if (!table.HasGeneratedName(column)) return true;
        }
        return false;
    }

    private static ExtractionDocumentTableCell CreateCell(string? text, string? role, int rowSpan = 1, int columnSpan = 1) {
        if (string.IsNullOrEmpty(text)) return new ExtractionDocumentTableCell(rowSpan, columnSpan, role);
        return new ExtractionDocumentTableCell(new ExtractionDocumentTextElement(new TextContent(text), null), rowSpan, columnSpan, role);
    }

    private void AddImage(OfficeDocumentAsset asset, ExtractionDocumentSection section, ReaderLocation? position = null, string? blockText = null) {
        AIContent payload = _options.IncludeAssetPayloads && asset.PayloadBytes is { Length: > 0 } bytes && !string.IsNullOrWhiteSpace(asset.MediaType)
            ? new DataContent(bytes, asset.MediaType!) { Name = asset.FileName }
            : new AIContent();
        payload.RawRepresentation = asset;

        string? ocrText = null;
        if (!string.IsNullOrEmpty(asset.Id) && _ocrTextByAssetId.TryGetValue(asset.Id, out OfficeDocumentBlock? ocrBlock)) {
            ocrText = ocrBlock.Text;
            if (!string.IsNullOrEmpty(ocrBlock.Recognition?.Provider)) AddProperty(payload, OfficeIMOExtractionPropertyNames.OcrProvider, ocrBlock.Recognition!.Provider);
            if (ocrBlock.Recognition?.Confidence is double confidence) AddProperty(payload, OfficeIMOExtractionPropertyNames.OcrConfidence, confidence);
        }

        string? alternativeText = !string.IsNullOrWhiteSpace(asset.AltText) ? asset.AltText
            : !string.IsNullOrWhiteSpace(blockText) ? blockText : null;
        var element = new ExtractionDocumentImageElement(payload, ocrText) { AlternativeText = alternativeText };
        if (!string.IsNullOrEmpty(asset.Id)) AddProperty(payload, OfficeIMOExtractionPropertyNames.AssetId, asset.Id);
        if (!string.IsNullOrWhiteSpace(asset.Title)) AddProperty(payload, OfficeIMOExtractionPropertyNames.AssetTitle, asset.Title);
        if (!string.IsNullOrWhiteSpace(asset.FileName)) AddProperty(payload, OfficeIMOExtractionPropertyNames.AssetFileName, asset.FileName);
        if (asset.Width is int width) AddProperty(payload, OfficeIMOExtractionPropertyNames.ImageWidth, width);
        if (asset.Height is int height) AddProperty(payload, OfficeIMOExtractionPropertyNames.ImageHeight, height);
        AddLocationProperties(payload, asset.Location);
        AddSources(element.Sources, FrameKey(asset.Location, out _) != null || position == null ? asset.Location : position, asset.Region);
        section.Elements.Add(element);
    }

    /// <summary>
    /// Assets are not part of the content traversal. Each image goes after the content item that shares its anchor,
    /// otherwise after the last item on the same page, slide or sheet. The rest are returned as unplaced.
    /// </summary>
    private List<OfficeDocumentAsset>?[] PlaceImages(List<OfficeDocumentContentItem> content, out List<OfficeDocumentAsset> trailing) {
        var placement = new List<OfficeDocumentAsset>?[content.Count];
        trailing = new List<OfficeDocumentAsset>();
        if (_result.Assets.Count == 0) return placement;

        Dictionary<string, int> byAnchor = new(StringComparer.Ordinal);
        Dictionary<string, int> lastByFrame = new(StringComparer.Ordinal);
        for (int i = 0; i < content.Count; i++) {
            ReaderLocation? location = ItemLocation(content[i]);
            if (location == null) continue;
            if (!string.IsNullOrEmpty(location.BlockAnchor)) byAnchor[location.BlockAnchor!] = i;
            string? frame = FrameKey(location, out _);
            if (frame != null) lastByFrame[frame] = i;
        }

        List<OfficeDocumentAsset> images = _result.Assets
            .Where(asset => IsImage(asset) && !IsNestedPath(asset.Location?.Path) && !IsFlattenedNestedImage(asset))
            .ToList();
        List<OfficeDocumentBlock> imageBlocks = content
            .Where(item => item.Block != null && string.Equals(item.Block.Kind, "image", StringComparison.OrdinalIgnoreCase))
            .Select(item => item.Block!)
            .ToList();
        // Some readers (HTML, EPUB) emit an image block in document order plus a separately numbered asset. A block
        // and an asset that share an anchor belong together; when the remaining counts agree, the n-th remaining
        // block is the n-th remaining asset, which gives the image its position.
        var paired = new HashSet<OfficeDocumentAsset>();
        var unmatchedBlocks = new List<OfficeDocumentBlock>();
        foreach (OfficeDocumentBlock block in imageBlocks) {
            ReaderLocation? blockLocation = block.Location;
            string? anchor = blockLocation?.BlockAnchor;
            OfficeDocumentAsset? match = string.IsNullOrEmpty(anchor) ? null : images.FirstOrDefault(image =>
                !paired.Contains(image)
                && string.Equals(image.Location.BlockAnchor, anchor, StringComparison.Ordinal)
                && SameContainer(blockLocation!, image.Location));
            if (match == null) {
                unmatchedBlocks.Add(block);
            } else {
                _imagesForBlocks[block] = match;
                paired.Add(match);
            }
        }
        List<OfficeDocumentAsset> unmatchedImages = images.Where(image => !paired.Contains(image)).ToList();
        // Order is only trusted when no pair lands in a conflicting file, page, slide or sheet.
        if (unmatchedBlocks.Count > 0 && unmatchedBlocks.Count == unmatchedImages.Count
            && Enumerable.Range(0, unmatchedBlocks.Count).All(i =>
                unmatchedBlocks[i].Location == null || SameContainer(unmatchedBlocks[i].Location!, unmatchedImages[i].Location))) {
            for (int i = 0; i < unmatchedImages.Count; i++) {
                _imagesForBlocks[unmatchedBlocks[i]] = unmatchedImages[i];
                paired.Add(unmatchedImages[i]);
            }
        }

        foreach (OfficeDocumentAsset asset in images) {
            if (!string.IsNullOrEmpty(asset.Id) && _ocrTextByAssetId.TryGetValue(asset.Id, out OfficeDocumentBlock? ocrBlock)) {
                _consumedOcrBlockIds.Add(ocrBlock.Id);
            }
            if (paired.Contains(asset)) continue;
            int index = -1;
            ReaderLocation location = asset.Location;
            if (!string.IsNullOrEmpty(location.BlockAnchor) && byAnchor.TryGetValue(location.BlockAnchor!, out int anchored)) {
                index = anchored;
            } else if (FrameKey(location, out _) is { } frame && lastByFrame.TryGetValue(frame, out int last)) {
                index = last;
            }
            if (index < 0) {
                trailing.Add(asset);
            } else {
                (placement[index] ??= new List<OfficeDocumentAsset>()).Add(asset);
            }
        }
        return placement;
    }

    /// <summary>Anchors are local to a file, page, slide or sheet, so a match needs every value both sides know to agree.</summary>
    private static bool SameContainer(ReaderLocation left, ReaderLocation right) =>
        Compatible(left.Path, right.Path) && Compatible(left.Sheet, right.Sheet)
        && (left.PageNumber == null || right.PageNumber == null || left.PageNumber == right.PageNumber)
        && (left.Slide == null || right.Slide == null || left.Slide == right.Slide);

    private static bool Compatible(string? left, string? right) =>
        string.IsNullOrEmpty(left) || string.IsNullOrEmpty(right) || string.Equals(left, right, StringComparison.Ordinal);

    private static ReaderLocation? ItemLocation(OfficeDocumentContentItem item) =>
        item.Location ?? item.Table?.Location ?? item.Block?.Location ?? item.Chunk?.Location;

    private static bool IsImage(OfficeDocumentAsset asset) =>
        string.Equals(asset.Kind, "image", StringComparison.OrdinalIgnoreCase)
        || (asset.MediaType?.StartsWith("image/", StringComparison.OrdinalIgnoreCase) ?? false);

    private ExtractionDocumentSection StartSection(int level) {
        _lists.Clear();
        while (_headings.Count > 0 && _headings[_headings.Count - 1].Level >= level) _headings.RemoveAt(_headings.Count - 1);
        var section = new ExtractionDocumentSection(null);
        if (_headings.Count == 0) {
            _document.Sections.Add(section);
        } else {
            _headings[_headings.Count - 1].Section.Elements.Add(section);
        }
        _headings.Add((level, section));
        return section;
    }

    /// <summary>The section for the next non-list element. Anything other than a list item closes the open list.</summary>
    private ExtractionDocumentSection CurrentSection() {
        _lists.Clear();
        if (_headings.Count > 0) return _headings[_headings.Count - 1].Section;
        if (_preamble == null) {
            // Content before the first heading still needs a root section, because documents hold sections only.
            _preamble = new ExtractionDocumentSection(null);
            _document.Sections.Add(_preamble);
        }
        return _preamble;
    }

    private void AddSources(List<ExtractionDocumentSourceReference> sources, ReaderLocation? location, OfficeDocumentRegion? region) {
        if (location == null) return;
        string? key = FrameKey(location, out int? pageNumber);
        if (key == null) return;
        ExtractionDocumentSourcePage frame = GetOrAddFrame(key, pageNumber);
        IEnumerable<ExtractionDocumentPoint> polygon = BuildPolygon(region);
        sources.Add(new ExtractionDocumentSourceReference(frame, polygon, null));
    }

    private IEnumerable<ExtractionDocumentPoint> BuildPolygon(OfficeDocumentRegion? region) {
        // Only PDF reports regions in a known frame (points, bottom-left origin). Text lines are baselines with no
        // height; a page-only reference is more honest than a zero-area polygon.
        if (!_options.IncludeRegions || !_hasPdfGeometry || region == null) return Array.Empty<ExtractionDocumentPoint>();
        if (!(region.Width > 0) || !(region.Height > 0)) return Array.Empty<ExtractionDocumentPoint>();
        double left = region.X, bottom = region.Y, right = region.X + region.Width, top = region.Y + region.Height;
        return new[] {
            new ExtractionDocumentPoint(left, top),
            new ExtractionDocumentPoint(right, top),
            new ExtractionDocumentPoint(right, bottom),
            new ExtractionDocumentPoint(left, bottom)
        };
    }

    private static OfficeDocumentRegion? TableRegion(ReaderTable table) {
        ReaderTableDiagnostics? diagnostics = table.Diagnostics;
        if (diagnostics == null || !diagnostics.HasGeometry) return null;
        return new OfficeDocumentRegion {
            X = diagnostics.XStart,
            Y = Math.Min(diagnostics.YBottom, diagnostics.YTop),
            Width = diagnostics.XEnd - diagnostics.XStart,
            Height = Math.Abs(diagnostics.YTop - diagnostics.YBottom)
        };
    }

    private ExtractionDocumentSourcePage GetOrAddFrame(string key, int? pageNumber) {
        if (_frames.TryGetValue(key, out ExtractionDocumentSourcePage? existing)) return existing;
        ExtractionDocumentPageDimensions? dimensions = null;
        ExtractionDocumentCoordinateUnit? unit = null;
        ExtractionDocumentCoordinateOrigin? origin = null;
        if (_hasPdfGeometry) {
            // PDF coordinates are always points from the bottom-left corner, whether or not the page size is known.
            unit = ExtractionDocumentCoordinateUnit.Point;
            origin = ExtractionDocumentCoordinateOrigin.BottomLeft;
            if (_pagesByKey.TryGetValue(key, out OfficeDocumentPage? page)
                && page.Width is double width && page.Height is double height && width > 0 && height > 0) {
                dimensions = new ExtractionDocumentPageDimensions(width, height);
            }
        }
        var frame = new ExtractionDocumentSourcePage(_framePrefix + key, pageNumber, dimensions, unit, origin);
        _frames[key] = frame;
        _document.SourcePages.Add(frame);
        return frame;
    }

    private static string? FrameKey(ReaderLocation location, out int? pageNumber) {
        pageNumber = null;
        if (location.PageNumber is int page && page > 0) {
            pageNumber = page;
            return PageKey(page);
        }
        if (location.Slide is int slide && slide > 0) {
            pageNumber = slide;
            return "slide-" + slide.ToString(CultureInfo.InvariantCulture);
        }
        if (!string.IsNullOrEmpty(location.Sheet)) return "sheet-" + location.Sheet;
        return null;
    }

    private static string PageKey(int number) => "page-" + number.ToString(CultureInfo.InvariantCulture);

    private void AddLocationProperties(AIContent payload, ReaderLocation? location) {
        string? ownPath = location?.Path;
        string? canonicalPath = RebasePath(ownPath, _result.Source.Path, _memberPath);
        string? path = ReaderNestedContent.IsDescendantPath(canonicalPath, _memberPath)
            ? canonicalPath : _memberPath ?? ownPath;
        if (!string.IsNullOrEmpty(path)) AddProperty(payload, OfficeIMOExtractionPropertyNames.SourcePath, path);
        if (location == null) return;
        if (!string.IsNullOrEmpty(location.Sheet)) AddProperty(payload, OfficeIMOExtractionPropertyNames.Sheet, location.Sheet);
        if (!string.IsNullOrEmpty(location.A1Range)) AddProperty(payload, OfficeIMOExtractionPropertyNames.CellRange, location.A1Range);
        if (location.Slide is int slide) AddProperty(payload, OfficeIMOExtractionPropertyNames.Slide, slide);
        if (!string.IsNullOrEmpty(location.HeadingPath)) AddProperty(payload, OfficeIMOExtractionPropertyNames.HeadingPath, location.HeadingPath);
        if (!string.IsNullOrEmpty(location.BlockAnchor)) AddProperty(payload, OfficeIMOExtractionPropertyNames.BlockAnchor, location.BlockAnchor);
    }

    private static void AddProperty(AIContent payload, string key, object? value) {
        (payload.AdditionalProperties ??= new AdditionalPropertiesDictionary())[key] = value;
    }

    /// <summary>
    /// Maps OfficeIMO block kinds onto the well-known roles of the shared model (camelCase, as published for
    /// <c>Microsoft.Extensions.DocumentExtraction</c>). Kinds with no shared equivalent, such as speaker notes or
    /// comments, keep the OfficeIMO kind as their role.
    /// </summary>
    internal static string? MapRole(string kind) {
        switch (kind.ToLowerInvariant()) {
            case "paragraph":
            case "text":
            case "text-block":
            case "":
                return null;
            case "title":
                return "title";
            case "heading":
                return "heading";
            case "caption":
                return "caption";
            case "footnote":
            case "endnote":
                return "footnote";
            case "list-item":
            case "listitem":
                return ListItemRole;
            case "code":
            case "code-block":
            case "codeblock":
                return "code";
            case "formula":
            case "equation":
            case "math":
                return "formula";
            case "quote":
            case "blockquote":
                return "quote";
            case "header":
            case "page-header":
                return "pageHeader";
            case "footer":
            case "page-footer":
                return "pageFooter";
            case "page-number":
                return "pageNumber";
            default:
                return kind;
        }
    }

    private static Dictionary<string, object?> DescribeLink(OfficeDocumentLink link) {
        var value = new Dictionary<string, object?>(StringComparer.Ordinal) { ["kind"] = link.Kind };
        SetIfPresent(value, "text", link.Text);
        SetIfPresent(value, "uri", link.Uri);
        SetIfPresent(value, "destinationName", link.DestinationName);
        if (link.DestinationPageNumber is int destinationPage) value["destinationPage"] = destinationPage;
        if (link.Location.PageNumber is int page) value["page"] = page;
        SetIfPresent(value, "blockAnchor", link.Location.BlockAnchor);
        return value;
    }

    private static Dictionary<string, object?> DescribeFormField(OfficeDocumentFormField field) {
        var value = new Dictionary<string, object?>(StringComparer.Ordinal) { ["kind"] = field.Kind };
        SetIfPresent(value, "name", field.Name);
        SetIfPresent(value, "value", field.Value);
        value["readOnly"] = field.IsReadOnly;
        value["required"] = field.IsRequired;
        if (field.Location.PageNumber is int page) value["page"] = page;
        return value;
    }

    private static Dictionary<string, object?> DescribeDiagnostic(OfficeDocumentDiagnostic diagnostic) => new(StringComparer.Ordinal) {
        ["severity"] = diagnostic.Severity.ToString(),
        ["category"] = diagnostic.Category.ToString(),
        ["code"] = diagnostic.Code,
        ["message"] = diagnostic.Message
    };

    private static void SetIfPresent(Dictionary<string, object?> target, string key, string? value) {
        if (!string.IsNullOrWhiteSpace(value)) target[key] = value;
    }
}
