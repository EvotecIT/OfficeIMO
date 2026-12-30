using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    private static void ProjectDrawingRich(OdgDocument document, string path, OpenDocumentRichResources resources,
        OpenDocumentRichBlocks blocks, OfficeDocumentReadResult result, CancellationToken token) {
        var pages = document.Pages;
        var read = new HashSet<XElement>();
        var outputPages = result.Pages.ToLookup(page => page.Location.PageNumber);
        for (int index = 0; index < pages.Count; index++) {
            token.ThrowIfCancellationRequested();
            OdgPage source = pages[index];
            ProjectShapes(source.Shapes, index + 1, null);
            foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadDrawingPage(document, source.Element, read, token))
                blocks.Add(item.Label == null ? item.Text : item.Label + ": " + item.Text, "paragraph",
                    new ReaderLocation { Path = path, PageNumber = index + 1, SourceBlockKind = "shape-text" });
            OfficeDocumentPage? page = outputPages[index + 1].FirstOrDefault();
            if (page != null) {
                try { page.Width = source.Width.ToPoints(); page.Height = source.Height.ToPoints(); }
                catch (Exception error) when (error is InvalidDataException || error is NotSupportedException) {
                    resources.AddDiagnostic("ODF_PAGE_DIMENSIONS_UNRESOLVED", error.Message, page.Location);
                }
            }
        }
        foreach (OdgMasterPage master in document.MasterPages) {
            token.ThrowIfCancellationRequested();
            ProjectShapes(master.Shapes, null, master.Name);
            foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadDrawingPage(document, master.Element, read, token))
                blocks.Add(item.Label == null ? item.Text : item.Label + ": " + item.Text, "paragraph",
                    new ReaderLocation { Path = path, SourceBlockKind = "master-shape", BlockAnchor = "styles.xml#" + master.Name });
        }

        void ProjectShapes(IEnumerable<OdgShape> source, int? page, string? master) {
            var pending = new Stack<(OdgShape Shape, bool InGroup)>();
            foreach (OdgShape shape in source.Reverse()) pending.Push((shape, false));
            int index = 0;
            while (pending.Count > 0) {
                token.ThrowIfCancellationRequested();
                var item = pending.Pop(); OdgShape shape = item.Shape;
                var location = new ReaderLocation { Path = path, PageNumber = page, SourceBlockIndex = index++,
                    SourceBlockKind = master == null ? "shape" : "master-shape", BlockAnchor = master == null ? "content.xml#" + (shape.XmlId ?? shape.Name) : "styles.xml#" + master + "/" + (shape.XmlId ?? shape.Name) };
                if (shape.IsGroup) { foreach (OdgShape child in shape.Children.Reverse()) pending.Push((child, true)); continue; }
                OfficeDocumentRegion? region = null;
                if (!item.InGroup && shape.ElementName is not "line" and not "connector" && string.IsNullOrWhiteSpace(shape.NativeTransform)) {
                    if (shape.TryReadBounds(out OfficeRect bounds)) region = OpenDocumentRichResources.Region(bounds);
                    else { resources.AddDiagnostic("ODF_GEOMETRY_UNRESOLVED", "Native relative geometry was retained without assigning an absolute region.", location); }
                }
                if (item.InGroup || !string.IsNullOrWhiteSpace(shape.NativeTransform))
                    resources.AddDiagnostic("ODF_GEOMETRY_TRANSFORM_NOT_APPLIED", "Shape geometry belongs to a group or authored transform; no computed absolute region was assigned.", location);
                read.UnionWith(OdfTextTraversal.Paragraphs(shape.TextRoot));
                if (!string.IsNullOrEmpty(shape.Text)) blocks.Add(shape.Text, "paragraph", location, region);
                foreach (OfficeDocumentModelLink link in shape.InspectHyperlinks())
                    resources.AddLink(link.Uri ?? string.Empty, link.Text ?? string.Empty, location);
                if (shape.ImagePath != null) resources.AddImage(shape.ImagePath, shape.ReadImageClip(), location, region);
            }
        }
    }
}
