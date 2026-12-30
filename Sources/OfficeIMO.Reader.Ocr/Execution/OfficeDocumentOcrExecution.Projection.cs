namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrExecutionExtensions {
    private static void CollectNestedOcrProjection(List<OfficeDocumentBlock> blocks, List<ReaderChunk> chunks, OfficeDocumentReadResult before,
        OfficeDocumentReadResult after, string documentId, string? documentPath, string originalVirtualPath,
        CancellationToken cancellationToken) {
        // Enrichment can promote the child's pre-existing fallback chunks to blocks and split content at a picture. Its Reader
        // has already projected that content; only the recognized text is new.
        var originalBlocks = new HashSet<OfficeDocumentBlock>(before.Blocks ?? Array.Empty<OfficeDocumentBlock>());
        foreach (OfficeDocumentBlock block in after.Blocks.Where(block => block.Location?.SourceBlockKind == "ocr-text" && !originalBlocks.Contains(block))) {
            cancellationToken.ThrowIfCancellationRequested();
            string id = ProjectId(documentId, block.Id);
            blocks.Add(new OfficeDocumentBlock {
                Id = id, Kind = block.Kind, Text = block.Text, Level = block.Level, Marker = block.Marker, ListIndex = block.ListIndex, ListId = block.ListId,
                Recognition = block.Recognition, Region = block.Region, Location = ProjectLocation(block.Location, before.Source?.Path, originalVirtualPath, documentPath, ProjectId(documentId, block.Location.BlockAnchor ?? block.Id))
            });
        }
        var originalChunks = new HashSet<ReaderChunk>(before.Chunks ?? Array.Empty<ReaderChunk>());
        foreach (ReaderChunk chunk in after.Chunks.Where(chunk => chunk.Location.SourceBlockKind == "ocr-text" && !originalChunks.Contains(chunk))) {
            cancellationToken.ThrowIfCancellationRequested();
            string id = ProjectId(documentId, chunk.Id);
            ReaderChunk projected = chunk.CopyForContainer();
            projected.Id = id;
            projected.Location = ProjectLocation(chunk.Location, before.Source?.Path, originalVirtualPath, documentPath,
                ProjectId(documentId, chunk.Location.BlockAnchor ?? chunk.Id));
            projected.ChunkHash = null; // A new container identity invalidates any chunk hash.
            chunks.Add(projected);
        }
    }

    // Places the text of all nested documents at once, because every placement rebuilds the parent's content.
    private static void PlaceNestedOcrProjection(OfficeDocumentReadResult parent, List<OfficeDocumentBlock> blocks, List<ReaderChunk> chunks, bool appendMarkdown) {
        OfficeDocumentOcrEnrichmentExtensions.InheritLogicalOrder(parent.Chunks,
            blocks.Select(static block => block.Location).Concat(chunks.Select(static chunk => chunk.Location)));
        if (blocks.Count > 0) {
            var replaced = new Dictionary<OfficeDocumentBlock, IReadOnlyList<OfficeDocumentBlock>>();
            parent.Blocks = OfficeDocumentOcrEnrichmentExtensions.PlaceBlocks(
                OfficeDocumentOcrEnrichmentExtensions.PreserveFallbackBlocks(parent), blocks, parent.Chunks, replaced);
        }
        if (appendMarkdown && blocks.Count > 0) {
            parent.Markdown = OfficeDocumentOcrEnrichmentExtensions.PlaceMarkdown(parent.Markdown, parent.Chunks,
                blocks.Select(static block => (block.Location, block.Text ?? string.Empty)).ToArray());
        }
        parent.Chunks = OfficeDocumentOcrEnrichmentExtensions.PlaceChunks(parent.Chunks, chunks);
    }

    private static string ProjectId(string documentId, string id) =>
        id.StartsWith(documentId + "/", StringComparison.Ordinal) ? id : documentId + "/" + id;

    private static string? ProjectPath(string? path, string? originalPath, string originalVirtualPath, string? documentPath) {
        if (string.IsNullOrWhiteSpace(path)) return documentPath;
        if (documentPath != null && (path == documentPath || IsNestedPath(documentPath, path!))) return path;
        if (!string.IsNullOrWhiteSpace(originalVirtualPath) && (path == originalVirtualPath || IsNestedPath(originalVirtualPath, path!)))
            return documentPath + path!.Substring(originalVirtualPath.Length);
        if (path == originalPath) return documentPath;
        if (!string.IsNullOrWhiteSpace(originalPath) && IsNestedPath(originalPath!, path!))
            return documentPath + path!.Substring(originalPath!.Length);
        return documentPath == null || System.IO.Path.IsPathRooted(path) ? path : documentPath + "!/" + path;
    }

    private static ReaderLocation ProjectLocation(ReaderLocation? input, string? originalPath, string originalVirtualPath, string? documentPath, string anchor) {
        input ??= new ReaderLocation();
        string? path = ProjectPath(input.Path, originalPath, originalVirtualPath, documentPath);
        var result = new ReaderLocation {
            PicturePlace = input.PicturePlace, PictureOrder = input.PictureOrder,
            Path = path, BlockIndex = input.BlockIndex, SourceBlockIndex = input.SourceBlockIndex,
            StartLine = input.StartLine, EndLine = input.EndLine,
            NormalizedStartLine = input.NormalizedStartLine, NormalizedEndLine = input.NormalizedEndLine,
            HeadingPath = input.HeadingPath, HeadingSlug = input.HeadingSlug,
            SourceBlockKind = input.SourceBlockKind, BlockAnchor = anchor,
            Sheet = input.Sheet, A1Range = input.A1Range, Slide = input.Slide, PageNumber = input.PageNumber, TableIndex = input.TableIndex
        };
        ReaderHeadingPath.SetHierarchyPath(result, ReaderHeadingPath.GetValidatedHierarchyPath(input));
        return result;
    }
}
