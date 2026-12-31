using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    private static void ProjectTextRich(OdtDocument document, string path, ReaderOptions options,
        OpenDocumentRichResources resources, OpenDocumentRichBlocks blocks, OfficeDocumentReadResult result, ProjectionBudget budget, CancellationToken token) {
        // The metadata pass revisits materialized cells without charging them twice.
        var resourceBudget = new ProjectionBudget(Math.Max(1, blocks.RemainingCharacters));
        var projected = new HashSet<XElement>();
        ILookup<int?, ReaderChunk>? chunks = null;
        int blockIndex = 0;
        ProjectStory(document.ContentBlocks, "body", null, false);
        // Headers and footers follow the text of the document, so their numbers continue after its last chunk.
        foreach (ReaderChunk chunk in result.Chunks) blockIndex = Math.Max(blockIndex, (chunk.Location.BlockIndex ?? -1) + 1);
        foreach (OdtHeaderFooter story in document.HeaderFooters) {
            token.ThrowIfCancellationRequested();
            ProjectStory(story.ContentBlocks, story.Kind, story.MasterPageName, true);
            if (story.IsDisplayed) ProjectRemainder(story.Element, "paragraph",
                new ReaderLocation { Path = path, SourceBlockIndex = blockIndex++, SourceBlockKind = story.Kind, BlockAnchor = "styles.xml#" + story.MasterPageName + "/" + story.Kind });
        }
        // Text boxes, tables in notes and other text that the typed views of a story leave out.
        void ProjectRemainder(XElement story, string kind, ReaderLocation location, bool isNote = false) {
            foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadAll(document, story, string.Empty, token))
                // The comments and shapes of a note are already part of the document text.
                if ((!isNote || item.Kind == OdfOutsideTextKind.Note || string.IsNullOrEmpty(item.Label)) && !IsCutTableText(item) && projected.Add(item.Source)) blocks.Add(item.Text, kind, location);
        }
        // Rows and columns past the table limits stay out.
        static bool IsCutTableText(OdfOutsideText item) => string.IsNullOrEmpty(item.Label) &&
            item.Source.Ancestors(OdfNamespaces.Table + "table").Any() &&
            !item.Source.Ancestors(OdfNamespaces.Text + "note").Any();
        void ProjectStory(IEnumerable<OdtContentBlock> source, string story, string? anchor, bool retainText) {
            foreach (OdtContentBlock block in source) {
                token.ThrowIfCancellationRequested();
                var location = new ReaderLocation { Path = path, SourceBlockIndex = blockIndex++,
                    SourceBlockKind = story == "body" ? block.Kind.ToString().ToLowerInvariant() : story,
                    BlockAnchor = anchor == null ? null : "styles.xml#" + anchor + "/" + story };
                if (block.Paragraph != null) ProjectParagraph(block.Paragraph, location, retainText);
                else if (block.Table != null) {
                    int maxRows = options.MaxTableRows;
                    if (retainText) {
                        budget.LimitRemainingCharacters(blocks.RemainingCharacters);
                        ReaderChunk table = BuildTableChunk(block.Table, path, location.SourceBlockIndex!.Value, options,
                            budget, token);
                        foreach (ReaderTable value in table.Tables!) value.Location = location;
                        result.Tables = result.Tables.Concat(table.Tables!).ToArray();
                        blocks.Add(table.Text, "table", location);
                        if (table.Warnings != null) foreach (string warning in table.Warnings)
                            resources.AddDiagnostic("ODF_STORY_TABLE_BOUNDED", warning, location);
                    }
                    var projection = new OdtCellProjection(resourceBudget, maxRows, token);
                    foreach (var row in block.Table.ReadRows(MaxTableColumns).Take(maxRows)) {
                        token.ThrowIfCancellationRequested();
                        var cells = row.Cells;
                        resourceBudget.ReserveTableCells(Math.Max(1, cells.Count));
                        foreach (OdtTableCell cell in cells)
                            projection.VisitParagraphs(cell, paragraph => ProjectParagraph(paragraph, location, false, isCell: true));
                    }
                }
            }
        }
        // The picture stands in the chunk of its paragraph or table, or between chunks when its paragraph has no text.
        ReaderLocation PlaceImage(OdtImage image, OdtParagraph paragraph, ReaderLocation location, IReadOnlyDictionary<XElement, int>? offsets) {
            var place = new ReaderLocation { Path = location.Path, SourceBlockIndex = location.SourceBlockIndex,
                SourceBlockKind = location.SourceBlockKind, BlockIndex = location.SourceBlockIndex };
            if (offsets == null || !offsets.TryGetValue(image.Element, out int offset)) return place;
            chunks ??= result.Chunks.ToLookup(static chunk => chunk.Location.BlockIndex);
            // Parts of a long paragraph have the same number.
            ReaderChunk[] owners = chunks[place.BlockIndex].Take(2).ToArray();
            if (owners.Length != 1) return place;
            // The chunk leaves out white space at the start of the paragraph.
            if (offset > 0) {
                string text = OdfTextCodec.ReadDisplayed(paragraph.Element);
                offset = Math.Max(0, offset - (text.Length - text.TrimStart().Length));
            }
            offset = Math.Min(offset, owners[0].Text.Length);
            ReaderPicturePlace.SetPart(place, owners, offset);
            ReaderPicturePlace.SetBlock(place, offset, owners[0].Text.Length);
            return place;
        }
        void ProjectParagraph(OdtParagraph paragraph, ReaderLocation location, bool retainText, bool isCell = false) {
            projected.Add(paragraph.Element);
            if (retainText) blocks.Add(OdfTextCodec.ReadDisplayed(paragraph.Element), paragraph.IsHeading ? "heading" : "paragraph", location);
            foreach (OdtHyperlink link in paragraph.Hyperlinks) resources.AddLink(link.Href, link.Text, location);
            IReadOnlyList<OdtImage> images = paragraph.Images;
            // The blocks of a header or footer are counted on their own and are not chunks of the body.
            bool isStory = location.BlockAnchor != null;
            IReadOnlyDictionary<XElement, int>? offsets = images.Count == 0 || isStory || isCell ? null : OdfTextCodec.ReadFrameOffsets(paragraph.Element);
            foreach (OdtImage image in images)
                resources.AddImage(image.Path, image.ReadImageClip(), isStory ? location : PlaceImage(image, paragraph, location, offsets));
            var pending = new Stack<OdtNote>(paragraph.Notes.Reverse());
            while (pending.Count > 0) {
                token.ThrowIfCancellationRequested();
                OdtNote note = pending.Pop();
                var noteLocation = new ReaderLocation { Path = path, SourceBlockKind = note.Kind?.ToString().ToLowerInvariant() ?? "note",
                    SourceBlockIndex = location.SourceBlockIndex, BlockAnchor = note.Id };
                if (!note.HasOnlyParagraphs) resources.AddDiagnostic("ODF_NOTE_PROFILE_PARTIAL", "The native note contains body elements outside its paragraph profile.", noteLocation);
                foreach (OdtParagraph child in note.Paragraphs) {
                    projected.Add(child.Element);
                    blocks.Add(OdfTextCodec.ReadDisplayed(child.Element), "note", noteLocation);
                    foreach (OdtHyperlink link in child.Hyperlinks) resources.AddLink(link.Href, link.Text, noteLocation);
                    foreach (OdtImage image in child.Images) resources.AddImage(image.Path, image.ReadImageClip(), noteLocation);
                    foreach (OdtNote nested in child.Notes.Reverse()) pending.Push(nested);
                }
                if (!note.HasOnlyParagraphs) ProjectRemainder(note.Element, "note", noteLocation, isNote: true);
            }
        }
    }
}
