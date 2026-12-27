using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private int isolatedFrameDepth;
        /// <summary>Options of the page that holds the outermost isolated frame, whose own page size covers only its content.</summary>
        private PdfCreateOptions? physicalPageOptions;

        /// <summary>
        /// Runs measurement or painting in a frame of its own on the current page. Enclosing containers, columns and floating
        /// content do not reach into it, and content inside it cannot start another page.
        /// </summary>
        private T InIsolatedFrame<T>(double left, double top, double frameWidth, double frameHeight,
            double pageWidth, double pageHeight, Func<T> action) {
            PdfCreateOptions outer = currentOpts;
            PdfCreateOptions frame = outer.CreateRunningContentFrame(pageHeight - top, top - frameHeight);
            frame.PageWidth = global::OfficeIMO.OfficeLength.Points(pageWidth);
            frame.PageHeight = global::OfficeIMO.OfficeLength.Points(pageHeight);
            frame.MarginLeft = global::OfficeIMO.OfficeLength.Points(left);
            frame.MarginRight = global::OfficeIMO.OfficeLength.Points(pageWidth - left - frameWidth);

            double savedWidth = width, savedTop = yStart, savedY = y, savedTopOffset = pageTopOffset;
            double savedImageReservation = imageMeasurementReservedHeight;
            double savedContainerTop = containerMeasurementTopPadding, savedContainerBottom = containerMeasurementBottomInset;
            double? savedKeepTop = measuredKeepFrameTop;
            PdfCreateOptions? savedKeepPage = measuredKeepPageOptions;
            ColumnFlowScope? savedColumns = activeColumnFlow, savedBalance = columnBalanceMeasurementScope;
            bool savedFootnotes = paintingFootnotes, savedFieldsFill = fieldsFillIsolatedFrame;
            bool fieldsFill = FieldsFillFrame || frameWidth < width - .001D;
            List<RepeatedFlow>? savedRepeats = activeColumnRepeats;
            var savedScopes = activeContainerScopes.ToArray();
            var savedSequences = activeBlockSequences.ToArray();
            var savedFloats = floatingTables.ToArray();
            PdfCreateOptions? savedPhysicalPage = physicalPageOptions;
            try {
                physicalPageOptions ??= outer;
                currentOpts = frame;
                width = frameWidth;
                yStart = y = top;
                pageTopOffset = imageMeasurementReservedHeight = containerMeasurementTopPadding = containerMeasurementBottomInset = 0D;
                measuredKeepFrameTop = null;
                measuredKeepPageOptions = null;
                activeColumnFlow = columnBalanceMeasurementScope = null;
                // The enclosing page's footnote area is already outside this frame.
                paintingFootnotes = true;
                fieldsFillIsolatedFrame = fieldsFill;
                activeColumnRepeats = null;
                activeContainerScopes.Clear();
                activeBlockSequences.Clear();
                floatingTables.Clear();
                isolatedFrameDepth++;
                return action();
            } finally {
                isolatedFrameDepth--;
                physicalPageOptions = savedPhysicalPage;
                currentOpts = outer;
                outer.MergeFontProgramUsageFrom(frame);
                width = savedWidth;
                yStart = savedTop;
                y = savedY;
                pageTopOffset = savedTopOffset;
                imageMeasurementReservedHeight = savedImageReservation;
                containerMeasurementTopPadding = savedContainerTop;
                containerMeasurementBottomInset = savedContainerBottom;
                measuredKeepFrameTop = savedKeepTop;
                measuredKeepPageOptions = savedKeepPage;
                activeColumnFlow = savedColumns;
                columnBalanceMeasurementScope = savedBalance;
                paintingFootnotes = savedFootnotes;
                fieldsFillIsolatedFrame = savedFieldsFill;
                activeColumnRepeats = savedRepeats;
                activeContainerScopes.Clear(); activeContainerScopes.AddRange(savedScopes);
                activeBlockSequences.Clear(); activeBlockSequences.AddRange(savedSequences);
                floatingTables.Clear(); floatingTables.AddRange(savedFloats);
            }
        }

        /// <summary>Paints blocks at the top of the current isolated frame, keeping their deferred layers inside the frame.</summary>
        private void PaintIsolatedBlocks(IReadOnlyList<IPdfBlock> blocks, IPdfBlock? owner) {
            StringBuilder outer = sb;
            var savedBehind = behindTextCanvases.ToArray();
            var savedInFront = inFrontOfTextCanvases.ToArray();
            behindTextCanvases.Clear();
            inFrontOfTextCanvases.Clear();
            int firstImage = currentPage!.Images.Count;
            sb = new StringBuilder();
            try {
                ProcessBlocks(blocks, owner);
                for (int index = firstImage; index < currentPage.Images.Count; index++) {
                    PageImage image = currentPage.Images[index];
                    if (!string.IsNullOrEmpty(image.InlineDrawToken)) continue;
                    image.InlineDrawToken = AllocateInlineImageDrawToken(currentPage);
                    sb.Append(image.InlineDrawToken);
                }
                ApplyDeferredTextLayers();
                outer.Append(sb);
            } finally {
                sb = outer;
                behindTextCanvases.Clear(); behindTextCanvases.AddRange(savedBehind);
                inFrontOfTextCanvases.Clear(); inFrontOfTextCanvases.AddRange(savedInFront);
            }
        }

        /// <summary>Reports a region of transformed content at its place on the page.</summary>
        private PdfLayoutRegion ToPageRegion(PdfLayoutRegion region) {
            if (isolatedFrameDepth == 0 || _canvasEffectToPage.Equals(OfficeTransform.Identity)) return region;
            var bounds = _canvasEffectToPage.TransformRectangleBounds(region.X.ToPoints(), region.Y.ToPoints(), region.Width.ToPoints(), region.Height.ToPoints());
            return new PdfLayoutRegion(region.PageNumber, bounds.Left, bounds.Top, bounds.Right - bounds.Left, bounds.Bottom - bounds.Top);
        }
    }
}
