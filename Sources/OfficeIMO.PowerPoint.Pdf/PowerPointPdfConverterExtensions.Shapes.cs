using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    private static void RenderShapes(PdfCore.PdfPageCanvas canvas, IReadOnlyList<PptCore.PowerPointShape> shapes, int slideNumber, double pageWidth, double pageHeight, PowerPointPdfExportOptions options, bool warnInvalidBounds, int groupDepth) {
        foreach (PptCore.PowerPointShape shape in shapes) {
            if (shape.Hidden && !options.Includes(PowerPointPdfContent.HiddenShapes)) {
                continue;
            }

            if (!TryGetShapeBox(shape, slideNumber, pageWidth, pageHeight, options, warnInvalidBounds, out double x, out double y, out double width, out double height)) {
                continue;
            }

            Action<PdfCore.PdfPageCanvas> render = target => RenderShapeContent(target, shape, x, y, width, height, slideNumber, pageWidth, pageHeight, options, warnInvalidBounds, groupDepth);
            // Clip against the slide, never the original shape box: autofit rows
            // and fixed-frame text may legitimately paint beyond that box.
            // A turned shape, a freeform one with points outside its frame and the shapes of a diagram can reach past the slide as well.
            if (shape is PptCore.PowerPointGroupShape or PptCore.PowerPointSmartArt || IsLineShape(shape) || shape.Rotation is not (null or 0D) || shape.ContainsCustomGeometry ||
                x < 0D || y < 0D || x + width > pageWidth || y + height > pageHeight)
                canvas.Clip(global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(pageWidth), global::OfficeIMO.OfficeLength.Points(pageHeight), render);
            else render(canvas);
        }
    }

    private static void RenderShapeContent(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointShape shape, double x, double y, double width, double height, int slideNumber, double pageWidth, double pageHeight, PowerPointPdfExportOptions options, bool warnInvalidBounds, int groupDepth) {
        if (shape is not PptCore.PowerPointImage && shape.Hyperlink is { IsAbsoluteUri: true })
            AddWarning(options, slideNumber, "shape-hyperlink-omitted", "The PowerPoint shape hyperlink was not exported as a PDF annotation.", lossKind: OfficeConversionLossKind.Omission);
        if (shape is PptCore.PowerPointTextBox textBox) {
            bool renderedGeometry = false;
            if (options.Includes(PowerPointPdfContent.TextBoxes)) {
                RenderTextBox(canvas, textBox, x, y, width, height, slideNumber, pageWidth, pageHeight, options, grouped: groupDepth > 0);
            } else if (options.Includes(PowerPointPdfContent.AutoShapes)) {
                renderedGeometry = RenderShapeOutline(canvas, textBox, x, y, width, height, slideNumber, options) == null;
            }
            if (renderedGeometry || options.Includes(PowerPointPdfContent.TextBoxes))
                RenderShapeSlideLink(canvas, shape, x, y, width, height, slideNumber, options);
            return;
        }

        if (shape is PptCore.PowerPointImage picture) {
            if (options.Includes(PowerPointPdfContent.Pictures)) {
                RenderPicture(canvas, picture, x, y, width, height, slideNumber, options);
            }
            return;
        }

        if (shape is PptCore.PowerPointTable table) {
            if (options.Includes(PowerPointPdfContent.Tables)) {
                // Group children retain authored coordinates under their affine;
                // compare against page bounds only in the slide coordinate space.
                RenderTable(canvas, table, x, y, width, height, slideNumber, options,
                    groupDepth == 0 ? pageWidth : null, groupDepth == 0 ? pageHeight : null, hasAncestorPageClip: groupDepth > 0);
                RenderShapeSlideLink(canvas, shape, x, y, width, height, slideNumber, options);
            }
            return;
        }

        if (shape is PptCore.PowerPointChart chart) {
            if (options.Includes(PowerPointPdfContent.Charts)) {
                RenderChart(canvas, chart, x, y, width, height, slideNumber, options);
                RenderShapeSlideLink(canvas, shape, x, y, width, height, slideNumber, options);
            }
            return;
        }

        if (shape is PptCore.PowerPointSmartArt smartArt) {
            if (options.Includes(PowerPointPdfContent.SmartArt)) {
                // Office caches the laid-out SmartArt shapes for exactly this purpose.
                if (smartArt.TryCreateCachedDrawing(out PptCore.PowerPointGroupShape cachedDrawing, out string? cachedDrawingFailure)) {
                    RenderGroupShape(canvas, cachedDrawing, x, y, width, height, slideNumber, pageWidth, pageHeight, options, warnInvalidBounds, groupDepth);
                } else {
                    RenderSmartArt(canvas, smartArt, x, y, width, height,
                        slideNumber, options, cachedDrawingFailure);
                }
                RenderShapeSlideLink(canvas, shape, x, y, width, height, slideNumber, options);
            }
            return;
        }

        if (shape is PptCore.PowerPointConnector connection) {
            if (options.Includes(PowerPointPdfContent.AutoShapes)) {
                RenderAutoShape(canvas, connection, x, y, width, height, slideNumber, options);
                RenderShapeSlideLink(canvas, shape, x, y, width, height, slideNumber, options);
            }
            return;
        }

        if (shape is PptCore.PowerPointAutoShape autoShape) {
            if (options.Includes(PowerPointPdfContent.AutoShapes)) {
                RenderAutoShape(canvas, autoShape, x, y, width, height, slideNumber, options);
                RenderShapeSlideLink(canvas, shape, x, y, width, height, slideNumber, options);
            }
            return;
        }

        if (shape is PptCore.PowerPointGroupShape groupShape) {
            if (shape.OwnerSlide != null) {
                RenderGroupShape(canvas, groupShape, x, y, width, height, slideNumber, pageWidth, pageHeight, options, warnInvalidBounds, groupDepth);
                RenderShapeSlideLink(canvas, shape, x, y, width, height, slideNumber, options);
            } else {
                AddWarning(options, slideNumber, "unsupported-shape", "Skipped a PowerPoint group shape because its owning slide context could not be resolved.", lossKind: OfficeConversionLossKind.Omission);
            }
            return;
        }

        if (shape is PptCore.PowerPointEmbeddedObject embedded) {
            if (!options.Includes(PowerPointPdfContent.Pictures)) return;
            if (embedded.PreviewPicture is { } preview) {
                RenderPicture(canvas, preview, x, y, width, height, slideNumber, options, embedded);
                RenderShapeSlideLink(canvas, shape, x, y, width, height, slideNumber, options);
                return;
            }
            AddWarning(options, slideNumber, "unsupported-shape", "Skipped a PowerPoint OLE object because the file has no picture of it.",
                lossKind: OfficeConversionLossKind.Omission);
            return;
        }

        AddWarning(options, slideNumber, "unsupported-shape", "Skipped unsupported PowerPoint shape content type '" + shape.ShapeContentType + "'.", lossKind: OfficeConversionLossKind.Omission);
    }

}
