using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    private static void ProjectTextRich(OdtDocument document, string path, ReaderOptions options,
        OpenDocumentRichResources resources, OpenDocumentRichBlocks blocks, OfficeDocumentReadResult result, ProjectionBudget budget, CancellationToken token) {
        // The metadata pass revisits materialized cells without charging them twice.
        var resourceBudget = new ProjectionBudget(Math.Max(1, blocks.RemainingCharacters));
        var projected = new HashSet<XElement>();
        ProjectStory(document.ContentBlocks, "body", null, false);
        foreach (OdtHeaderFooter story in document.HeaderFooters) {
            token.ThrowIfCancellationRequested();
            ProjectStory(story.ContentBlocks, story.Kind, story.MasterPageName, true);
            if (story.IsDisplayed) ProjectRemainder(story.Element, "paragraph",
                new ReaderLocation { Path = path, SourceBlockKind = story.Kind, BlockAnchor = "styles.xml#" + story.MasterPageName + "/" + story.Kind });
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
            int index = 0;
            foreach (OdtContentBlock block in source) {
                token.ThrowIfCancellationRequested();
                var location = new ReaderLocation { Path = path, SourceBlockIndex = index++,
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
                            projection.VisitParagraphs(cell, paragraph => ProjectParagraph(paragraph, location, false));
                    }
                }
            }
        }
        void ProjectParagraph(OdtParagraph paragraph, ReaderLocation location, bool retainText) {
            projected.Add(paragraph.Element);
            if (retainText) blocks.Add(OdfTextCodec.ReadDisplayed(paragraph.Element), paragraph.IsHeading ? "heading" : "paragraph", location);
            foreach (OdtHyperlink link in paragraph.Hyperlinks) resources.AddLink(link.Href, link.Text, location);
            foreach (OdtImage image in paragraph.Images) resources.AddImage(image.Path, image.ReadImageClip(), location);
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
