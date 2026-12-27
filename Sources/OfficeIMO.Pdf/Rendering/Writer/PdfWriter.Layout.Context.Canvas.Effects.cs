using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private OfficeTransform _canvasEffectToPage = OfficeTransform.Identity;

        private void RenderCanvasEffect(PdfCanvasEffectItem item) {
            bool previousHidden = _diagnosticPaintHidden;
            _diagnosticPaintHidden |= item.Opacity <= 0D;
            try {
                if (item.Opacity >= 1D && item.BlendMode == OfficeBlendMode.Normal && !item.Isolated) {
                    OfficeTransform transform = ConvertTopLeftCanvasTransform(item.Transform, currentOpts.PageHeight.ToPoints());
                    RenderOpaqueEffectGroupInline(transform, () => RenderCanvasItems(item.Items));
                    return;
                }

                if (item.Mask != null) {
                    RenderMaskedEffect(item);
                    return;
                }
                RenderEffectGroup(item.Transform, item.Opacity, item.BlendMode, () => RenderCanvasItems(item.Items),
                    forceForm: item.Isolated);
            } finally {
                _diagnosticPaintHidden = previousHidden;
            }
        }

        private void RenderMaskedEffect(PdfCanvasEffectItem item) {
            OfficeTransform transform = ConvertTopLeftCanvasTransform(item.Transform, currentOpts.PageHeight.ToPoints());
            PageEffectGroup mask = RenderMaskGroup(transform, dataColors: true, () => RenderCanvasItems(item.Mask!));
            RenderMaskedGroup(mask, OfficeSoftMaskMode.Luminosity, item.Transform, item.Opacity, item.BlendMode, () => RenderCanvasItems(item.Items));
        }

        /// <summary>Renders a mask form that belongs to a graphics state instead of the page content.</summary>
        private PageEffectGroup RenderMaskGroup(OfficeTransform contentToPage, bool dataColors, Action renderMask) {
            int start = sb.Length;
            bool previousLinks = _suppressDrawingLinks;
            bool previousWrappers = _suppressCanvasAccessibilityWrappers;
            bool previousText = _suppressCanvasActualTextChildren;
            bool previousOpacityData = _drawingIsOpacityData;
            OfficeTransform previousEffectToPage = _canvasEffectToPage;
            _suppressDrawingLinks = true;
            _suppressCanvasAccessibilityWrappers = true;
            _suppressCanvasActualTextChildren = true;
            // Luminosity colors encode opacity, so all nested mask resources
            // retain their numeric values instead of following print conversion.
            _drawingIsOpacityData |= dataColors;
            _canvasEffectToPage = contentToPage.Then(previousEffectToPage);
            try {
                RenderEffectGroup(OfficeTransform.Identity, 1D, OfficeBlendMode.Normal, renderMask, forceForm: true);
                return currentPage!.EffectGroups[currentPage.EffectGroups.Count - 1];
            } finally {
                sb.Length = start;
                _suppressDrawingLinks = previousLinks;
                _suppressCanvasAccessibilityWrappers = previousWrappers;
                _suppressCanvasActualTextChildren = previousText;
                _drawingIsOpacityData = previousOpacityData;
                _canvasEffectToPage = previousEffectToPage;
            }
        }

        private void RenderMaskedGroup(PageEffectGroup mask, OfficeSoftMaskMode mode, OfficeTransform transform, double opacity, OfficeBlendMode blendMode, Action renderContent) {
            int contentStart = sb.Length;
            RenderEffectGroup(transform, 1D, OfficeBlendMode.Normal, renderContent, forceForm: true);
            PageEffectGroup contentGroup = currentPage!.EffectGroups[currentPage.EffectGroups.Count - 1];
            contentGroup.SoftMask = mask;
            contentGroup.SoftMaskMode = mode;
            // Composite the completed masked result before applying group opacity.
            // Sharing its alpha state with the mask invocation attenuates the mask
            // as well as the result in PDF consumers.
            if (opacity >= 1D && blendMode == OfficeBlendMode.Normal) return;
            string maskedContent = sb.ToString(contentStart, sb.Length - contentStart);
            sb.Length = contentStart;
            RenderEffectGroup(OfficeTransform.Identity, opacity, blendMode, () => sb.Append(maskedContent), forceForm: true);
        }

        private void RenderEffectGroup(OfficeTransform topLeftPageTransform, double opacity, Action renderContent) =>
            RenderEffectGroup(topLeftPageTransform, opacity, OfficeBlendMode.Normal, renderContent);

        private void RenderEffectGroup(OfficeTransform topLeftPageTransform, double opacity, OfficeBlendMode blendMode, Action renderContent, bool forceForm = false) {
            OfficeTransform transform = ConvertTopLeftCanvasTransform(topLeftPageTransform, currentOpts.PageHeight.ToPoints());
            if (!forceForm && opacity >= 1D && blendMode == OfficeBlendMode.Normal && WritesOpaqueGroupsInline) {
                RenderOpaqueEffectGroupInline(transform, renderContent);
                return;
            }

            int annotationStart = currentPage!.Annotations.Count;
            int textAnnotationStart = currentPage.TextAnnotations.Count;
            int freeTextAnnotationStart = currentPage.FreeTextAnnotations.Count;
            int highlightAnnotationStart = currentPage.HighlightAnnotations.Count;
            int imageStart = currentPage.Images.Count;
            int formFieldStart = currentPage.FormFields.Count;
            string? opacityState = EnsureGraphicsState(opacity, opacity, blendMode);
            int contentStart = sb.Length;
            OfficeTransform previousEffectToPage = _canvasEffectToPage;
            _canvasEffectToPage = transform.Then(previousEffectToPage);
            _canvasClipDepth++;
            try {
                renderContent();
            } finally {
                _canvasClipDepth--;
                _canvasEffectToPage = previousEffectToPage;
            }

            CompleteTableShadows(contentStart);
            string groupContent = sb.ToString(contentStart, sb.Length - contentStart);
            sb.Length = contentStart;
            // The enclosing ActualText span owns this paint, including translucent Forms.
            // Artifact marking here would illegally nest Artifact inside tagged content.
            ResolveEffectGroupBounds(transform, out double boundsLeft, out double boundsBottom, out double boundsRight, out double boundsTop);
            string token = InlineEffectGroupTokenPrefix + (currentPage.EffectGroups.Count + 1).ToString("D6", CultureInfo.InvariantCulture) + "\n";
            currentPage.EffectGroups.Add(new PageEffectGroup {
                Content = pageContents.Store(groupContent),
                Token = token,
                Transform = transform,
                BoundsLeft = boundsLeft,
                BoundsBottom = boundsBottom,
                BoundsRight = boundsRight,
                BoundsTop = boundsTop,
                IsOpacityData = _drawingIsOpacityData,
                GraphicsStateName = opacityState
            });
            sb.Append(token);
            TransformCanvasRectangles(currentPage.Annotations, annotationStart, transform);
            TransformCanvasRectangles(currentPage.TextAnnotations, textAnnotationStart, transform);
            TransformCanvasRectangles(currentPage.FreeTextAnnotations, freeTextAnnotationStart, transform);
            TransformCanvasRectangles(currentPage.HighlightAnnotations, highlightAnnotationStart, transform);
            TransformCanvasPageImageBounds(currentPage.Images, imageStart, transform);
            TransformCanvasRectangles(currentPage.FormFields, formFieldStart, transform);
            pageDirty = true;
        }

        /// <summary>True while an opaque group is written into the page content rather than into a form of its own.</summary>
        private bool WritesOpaqueGroupsInline =>
            currentOpts.TaggedStructureMode != PdfTaggedStructureMode.CatalogMarkers ||
            _suppressCanvasAccessibilityWrappers ||
            _suppressCanvasActualTextChildren;

        private void RenderOpaqueEffectGroupInline(OfficeTransform transform, Action renderContent) {
            int annotationStart = currentPage!.Annotations.Count;
            int textAnnotationStart = currentPage.TextAnnotations.Count;
            int freeTextAnnotationStart = currentPage.FreeTextAnnotations.Count;
            int highlightAnnotationStart = currentPage.HighlightAnnotations.Count;
            int imageStart = currentPage.Images.Count;
            int formFieldStart = currentPage.FormFields.Count;
            ContentStreamBuilder.AppendGraphicsSave(sb);
            if (!transform.Equals(OfficeTransform.Identity)) {
                ContentStreamBuilder.AppendGraphicsTransform(sb, transform);
            }
            OfficeTransform previousEffectToPage = _canvasEffectToPage;
            _canvasEffectToPage = transform.Then(previousEffectToPage);
            _canvasClipDepth++;
            try {
                renderContent();
            } finally {
                _canvasClipDepth--;
                _canvasEffectToPage = previousEffectToPage;
                ContentStreamBuilder.AppendGraphicsRestore(sb);
            }

            TransformCanvasRectangles(currentPage.Annotations, annotationStart, transform);
            TransformCanvasRectangles(currentPage.TextAnnotations, textAnnotationStart, transform);
            TransformCanvasRectangles(currentPage.FreeTextAnnotations, freeTextAnnotationStart, transform);
            TransformCanvasRectangles(currentPage.HighlightAnnotations, highlightAnnotationStart, transform);
            TransformCanvasPageImageBounds(currentPage.Images, imageStart, transform);
            TransformCanvasRectangles(currentPage.FormFields, formFieldStart, transform);
            pageDirty = true;
        }

        private void ResolveEffectGroupBounds(
            OfficeTransform transform,
            out double left,
            out double bottom,
            out double right,
            out double top) {
            left = 0D;
            bottom = 0D;
            right = currentOpts.PageWidth.ToPoints();
            top = currentOpts.PageHeight.ToPoints();
            // A nested Form is clipped before its own and its ancestors' matrices are applied.
            // Its local bounds must retain everything that the complete transform can expose.
            if (!transform.Then(_canvasEffectToPage).TryInvert(out OfficeTransform inverse)) return;

            (left, bottom, right, top) = inverse.TransformRectangleBounds(
                0D,
                0D,
                currentOpts.PageWidth.ToPoints(),
                currentOpts.PageHeight.ToPoints());
        }

        private static void TransformCanvasPageImageBounds(System.Collections.Generic.List<PageImage> images, int startIndex, OfficeTransform transform) {
            for (int index = startIndex; index < images.Count; index++) {
                PageImage image = images[index];
                (double x, double y, double width, double height) = EffectivePageImageBounds(image);
                (double left, double bottom, double right, double top) = TransformRectangle(x, y, x + width, y + height, transform);
                image.EffectiveX = left;
                image.EffectiveY = bottom;
                image.EffectiveW = right - left;
                image.EffectiveH = top - bottom;
            }
        }

        private static (double X, double Y, double Width, double Height) EffectivePageImageBounds(PageImage image) {
            if (image.EffectiveX.HasValue && image.EffectiveY.HasValue && image.EffectiveW.HasValue && image.EffectiveH.HasValue) {
                return (image.EffectiveX.Value, image.EffectiveY.Value, image.EffectiveW.Value, image.EffectiveH.Value);
            }

            OfficeTransform imageTransform = new OfficeImageProjection(
                new OfficeImagePlacement(image.X, image.Y, image.W, image.H),
                rotationDegrees: image.RotationAngle,
                rotationCenterX: image.RotationCenterX,
                rotationCenterY: image.RotationCenterY,
                flipHorizontal: image.HorizontalFlip,
                flipVertical: image.VerticalFlip)
                .CreateUnitSquareTransform();
            (double left, double bottom, double right, double top) = imageTransform.TransformRectangleBounds(0D, 0D, 1D, 1D);
            return (left, bottom, right - left, top - bottom);
        }

        private static OfficeTransform ConvertTopLeftCanvasTransform(OfficeTransform transform, double pageHeight) =>
            new OfficeTransform(
                transform.M11,
                -transform.M12,
                -transform.M21,
                transform.M22,
                transform.M21 * pageHeight + transform.OffsetX,
                pageHeight * (1D - transform.M22) - transform.OffsetY);
    }
}
