using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        // The drawings anchored to the paragraphs of the ordered cell being painted.
        private List<(PdfCanvasBlock Canvas, double Left, double Top, double SpaceBefore, double Rise,
            IReadOnlyList<List<RichSeg>> Lines, IReadOnlyList<double> Heights)>? orderedCellCanvases;

        /// <summary>Paints an already accepted contained fragment inside the outer cell's physical frame.</summary>
        private void PaintContainedCell(PreparedTableGeometry geometry, TableRowSlice slice, TableCellLayout cell,
            double left, double top, double width, double height, int? rowStructure, bool header) {
            // Every nested table is painted from here, and the caller may have started with a small stack.
            if (!OfficeExecutionStack.HasRoom() && PaintContainedCellOnLargerStack(geometry, slice, cell, left, top, width, height, rowStructure, header)) return;
            slice.CellFragments!.TryGetValue(cell.Column, out NoteFlowFragment? fragment);
            PreparedCellFlow prepared = geometry.CellFlows[slice.Row].First(flow => flow.Cell.Column == cell.Column);
            PaintOrderedCellFragment(geometry.Style, slice.Row, cell, prepared, fragment, left, top, width, height,
                slice.StartLine == 0 && slice.CompletesCellRow, slice.StartLine == 0, rowStructure, header, 1,
                cut: GetTableRowFixedHeight(geometry.Style, slice.Row).HasValue);
        }

        private bool PaintContainedCellOnLargerStack(PreparedTableGeometry geometry, TableRowSlice slice, TableCellLayout cell,
            double left, double top, double width, double height, int? rowStructure, bool header) =>
            OfficeExecutionStack.TryRun(() => {
                PaintContainedCell(geometry, slice, cell, left, top, width, height, rowStructure, header);
                return true;
            }, OfficeExecutionStack.MinimumStackBytes, out bool painted) && painted;

        private void PaintOrderedCellFragment(PdfTableStyle style, int row, TableCellLayout cell, PreparedCellFlow prepared,
            NoteFlowFragment? fragment, double left, double top, double width, double height, bool whole, bool first,
            int? rowStructure, bool header, int rowSpan, bool cut) {
            double padLeft = GetTableCellPaddingLeft(style, row, cell.Column);
            double padTop = GetTableCellPaddingTop(style, row, cell.Column);
            double padBottom = GetTableCellPaddingBottom(style, row, cell.Column);
            // A merged cell starts here even when its first content needs the next frame.
            if (first) AddTableCellNamedDestinationName(cell.NamedDestinationName, top);
            // A cell without content in this part of its row still holds its column.
            string headerScope = GetTableCellHeaderScope(style, row, cell.Column, header);
            int? structure = RegisterStructureContainer(headerScope.Length != 0 ? "TH" : "TD", rowStructure,
                headerScope, cell.ColumnSpan, rowSpan, logicalOrder: style.GetReadingOrder(cell.Column));
            if (fragment == null) {
                if (first && cell.AnchoredImages.Count > 0) RenderTableCellAnchoredImages(cell, left + padLeft, top - padTop, null);
                return;
            }
            double available = Math.Max(0D, height - padTop - padBottom);
            double unused = Math.Max(0D, available - fragment.Height);
            // Continuing stories start at the top of each new physical fragment;
            // vertical alignment applies only when the complete source cell fits.
            OfficeTextVerticalAlignment align = whole
                ? GetTableCellVerticalAlignment(style, row, cell.Column, cell.ColumnSpan) : OfficeTextVerticalAlignment.Top;
            double offset = align == OfficeTextVerticalAlignment.Center ? unused / 2D : align == OfficeTextVerticalAlignment.Bottom ? unused : 0D;
            double contentTop = top - padTop - offset + style.RowBaselineOffset.ToPoints(), textTop = contentTop;
            TableCellContentFrame clip = GetTableCellInkClipFrame(style, row, cell.Column, left, top, width, height);
            int annotationStart = currentPage!.Annotations.Count, imageStart = currentPage.Images.Count, fieldStart = currentPage.FormFields.Count;
            var canvases = orderedCellCanvases;
            var ownCanvases = orderedCellCanvases = new();
            var borders = orderedCellBorders;
            var ownBorders = orderedCellBorders = new();
            var shadingClip = orderedCellShadingClip;
            orderedCellShadingClip = GetTableCellShadingClip(style, clip);
            BeginRoundedClip(sb, clip.Left, clip.Top - clip.Height, clip.Width, clip.Height, 0D, false, false, false, false);
            PaintFootnoteUnits(prepared.Units, fragment.Start, fragment.Count, ref contentTop, fragment.Height,
                fragment.Tables, fragment.StartTable != null, left + padLeft, structure, "P");
            // A row of exact height holds more than it shows.
            if (cut) CutImagesAndFields(clip, imageStart, fieldStart);
            EndRoundedClip(sb);
            PaintInlineFrames();
            orderedCellCanvases = canvases;
            orderedCellBorders = borders;
            orderedCellShadingClip = shadingClip;
            foreach (CellParagraphFrameBox box in ownBorders) PaintCellParagraphBorders(box, cut ? clip : null);
            ClipLinkAnnotations(currentPage!.Annotations, annotationStart, clip.Left, clip.Top - clip.Height,
                clip.Width, clip.Height, imagesOnly: !cut);
            // Drawings that float beside the text can reach past the cell, so its edges do not cut them.
            foreach (var floating in ownCanvases) {
                var previous = (paragraphCanvasLeft, paragraphCanvasCell);
                (paragraphCanvasLeft, paragraphCanvasCell) = (floating.Left, new(GetTableCellAnchorArea(cell, prepared.Width), textTop, top, floating.Rise));
                try { RenderParagraphCanvasBesideLines(floating.Lines, floating.Heights, () => RenderParagraphCanvas(floating.Canvas, floating.Top, floating.SpaceBefore)); }
                finally { (paragraphCanvasLeft, paragraphCanvasCell) = previous; }
            }
            annotationStart = currentPage.Annotations.Count;
            if (first && cell.AnchoredImages.Count > 0) RenderTableCellAnchoredImages(cell, left + padLeft, textTop, structure);
            ClipLinkAnnotations(currentPage!.Annotations, annotationStart, clip.Left, clip.Top - clip.Height,
                clip.Width, clip.Height, imagesOnly: true);
            string? uri = cell.LinkUri;
            string? destination = cell.LinkDestinationName;
            if (HasCellLinkTarget(uri, destination)) {
                currentPage!.Annotations.Add(new LinkAnnotation {
                    X1 = left + padLeft, X2 = left + padLeft + prepared.Width, Y1 = top - height, Y2 = top,
                    Uri = uri, DestinationName = destination, Contents = cell.LinkContents ?? cell.Text,
                    StructElementIndex = structure
                });
            }
            pageDirty = true;
        }

        // Pictures are painted after the page's text and fields are not page content, so the cell's clip reaches neither.
        private void CutImagesAndFields(TableCellContentFrame clip, int imageStart, int fieldStart) {
            double right = clip.Left + clip.Width, bottom = clip.Top - clip.Height;
            for (int index = imageStart; index < currentPage!.Images.Count; index++) {
                PageImage image = currentPage.Images[index];
                if (image.IsBackgroundDecoration || !string.IsNullOrEmpty(image.InlineDrawToken)) continue;
                GetImageAnnotationBounds(image, out double x1, out double y1, out double x2, out double y2);
                if (x1 >= clip.Left - .001D && x2 <= right + .001D && y1 >= bottom - .001D && y2 <= clip.Top + .001D) continue;
                image.InlineDrawToken = AllocateInlineImageDrawToken(currentPage);
                sb.Append(image.InlineDrawToken);
            }
            ClipFrameRectangles(currentPage.FormFields, fieldStart, clip.Left, bottom, right, clip.Top, field => (field.X1, field.Y1, field.X2, field.Y2), null);
        }
    }
}
