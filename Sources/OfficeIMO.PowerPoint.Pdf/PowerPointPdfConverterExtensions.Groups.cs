using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    private static void RenderGroupShape(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointGroupShape groupShape,
        double groupX, double groupY, double groupWidth, double groupHeight,
        int slideNumber, double pageWidth, double pageHeight, PowerPointPdfExportOptions options, bool warnInvalidBounds, int groupDepth) {
        if (!options.AllowsGroupDepth(groupDepth)) {
            AddWarning(options, slideNumber, "group-depth-limit", "Skipped nested PowerPoint group shape content because MaxGroupShapeDepth was reached.", lossKind: OfficeConversionLossKind.Omission);
            return;
        }

        OfficeXmlNode transform = groupShape.XmlElement.Child(PresentationNamespace, "grpSpPr").Child(DrawingNamespace, "xfrm");
        var frame = new OfficeImageFrameTransform(transform.Int32Attribute("rot") / 60000D ?? 0D,
            groupX + groupWidth / 2D, groupY + groupHeight / 2D,
            transform.BooleanAttribute("flipH") == true, transform.BooleanAttribute("flipV") == true);
        if (groupShape.XmlElement.Child(PresentationNamespace, "grpSpPr").Child(DrawingNamespace, "effectLst").FirstChild.IsNone) {
            RenderContent();
            return;
        }
        // The effects follow the pictures of the group, which are drawn again as its content.
        options.ImageBudget.KeepImages(() => {
            RenderGroupEffects(canvas, groupShape, groupX, groupY, groupWidth, groupHeight, slideNumber, options, groupDepth);
            RenderContent();
        });

        void RenderContent() {
            if (frame.HasTransform) {
                canvas.Effect(frame.CreateDestinationTransform(), 1D, target =>
                    RenderGroupChildren(target, groupShape, groupX, groupY, groupWidth, groupHeight,
                        slideNumber, pageWidth, pageHeight, options, warnInvalidBounds, groupDepth));
            } else {
                RenderGroupChildren(canvas, groupShape, groupX, groupY, groupWidth, groupHeight,
                    slideNumber, pageWidth, pageHeight, options, warnInvalidBounds, groupDepth);
            }
        }
    }

    /// <summary>The kinds of slide content a PDF export draws, for a picture of the same content.</summary>
    private static PptCore.PowerPointSlideImageContent ToImageContent(PowerPointPdfExportOptions options) {
        PptCore.PowerPointSlideImageContent content = PptCore.PowerPointSlideImageContent.None;
        void Map(PowerPointPdfContent kind, PptCore.PowerPointSlideImageContent same) { if (options.Includes(kind)) content |= same; }
        Map(PowerPointPdfContent.Pictures, PptCore.PowerPointSlideImageContent.Pictures);
        Map(PowerPointPdfContent.AutoShapes, PptCore.PowerPointSlideImageContent.AutoShapes);
        Map(PowerPointPdfContent.TextBoxes, PptCore.PowerPointSlideImageContent.TextBoxes);
        Map(PowerPointPdfContent.Tables, PptCore.PowerPointSlideImageContent.Tables);
        Map(PowerPointPdfContent.Charts, PptCore.PowerPointSlideImageContent.Charts);
        Map(PowerPointPdfContent.SmartArt, PptCore.PowerPointSlideImageContent.SmartArt);
        Map(PowerPointPdfContent.HiddenShapes, PptCore.PowerPointSlideImageContent.HiddenShapes);
        return content;
    }

    /// <summary>Draws the shadow and glow a group casts as a whole below its content.</summary>
    private static void RenderGroupEffects(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointGroupShape groupShape, double x, double y, double width, double height,
        int slideNumber, PowerPointPdfExportOptions options, int groupDepth) {
        if (width <= 0D || height <= 0D) return;
        var diagnostics = new List<OfficeDiagnostic>();
        var imageOptions = new PptCore.PowerPointImageExportOptions { MaxGroupShapeDepth = options.MaxGroupShapeDepth, Content = ToImageContent(options) };
        OfficeDrawing? effects = PptCore.PowerPointSlideImageRenderer.CreateGroupEffectsDrawing(groupShape, width, height,
            CreatePaintContext(groupShape, x, y, diagnostics, options), imageOptions, options.ImageBudget, groupDepth);
        if (effects != null) canvas.DrawingForClippedRendering(effects, x, y, width, height);
        AddShapeDiagnostics(diagnostics, slideNumber, options);
    }

    private static void RenderGroupChildren(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointGroupShape groupShape,
        double groupX, double groupY, double groupWidth, double groupHeight,
        int slideNumber, double pageWidth, double pageHeight, PowerPointPdfExportOptions options, bool warnInvalidBounds, int groupDepth) {
        IReadOnlyList<PptCore.PowerPointShape> children = groupShape.OwnerSlide!.GetGroupChildren(groupShape, shown: true);
        foreach (PptCore.PowerPointShape child in children) {
            if (child.Hidden && !options.Includes(PowerPointPdfContent.HiddenShapes)) {
                continue;
            }

            child.TryGetExportBoundsPoints(out double x, out double y, out double width, out double height);
            bool renderable = IsLineShape(child) ? width >= 0 && height >= 0 && (width > 0 || height > 0)
                : width > 0 && height > 0;
            if (!renderable) {
                if (warnInvalidBounds) AddWarning(options, slideNumber, "invalid-shape-bounds", "Skipped a PowerPoint group child with non-positive PDF bounds.", lossKind: OfficeConversionLossKind.Omission);
                continue;
            }

            double originalX = x, originalY = y, originalWidth = width, originalHeight = height;
            MapGroupChildBox(groupShape, groupX, groupY, groupWidth, groupHeight, ref x, ref y, ref width, ref height);
            // The root group owns the page-space clip. A local clip here would rotate with
            // the ancestors and discard children that transform back onto the slide.
            if (child is PptCore.PowerPointTable) {
                // Keep the canonical table in its authored coordinate space.
                // One affine scales its text, margins, leading and strokes as
                // well as its grid; the ancestor group already owns page clipping.
                double scaleX = width / originalWidth;
                double scaleY = height / originalHeight;
                canvas.Effect(new OfficeTransform(scaleX, 0D, 0D, scaleY,
                    x - originalX * scaleX, y - originalY * scaleY), 1D,
                    target => RenderShapeContent(target, child, originalX, originalY, originalWidth, originalHeight,
                        slideNumber, pageWidth, pageHeight, options, warnInvalidBounds, groupDepth + 1));
            } else {
                RenderShapeContent(canvas, child, x, y, width, height, slideNumber, pageWidth, pageHeight, options, warnInvalidBounds, groupDepth + 1);
            }
        }
    }

    private static void MapGroupChildBox(PptCore.PowerPointGroupShape groupShape,
        double groupX, double groupY, double groupWidth, double groupHeight,
        ref double x, ref double y, ref double width, ref double height) {
        OfficeXmlNode transform = groupShape.XmlElement.Child(PresentationNamespace, "grpSpPr").Child(DrawingNamespace, "xfrm");
        long? groupXEmu = transform.Child(DrawingNamespace, "off").Int64Attribute("x");
        long? groupYEmu = transform.Child(DrawingNamespace, "off").Int64Attribute("y");
        long? groupWidthEmu = transform.Child(DrawingNamespace, "ext").Int64Attribute("cx");
        long? groupHeightEmu = transform.Child(DrawingNamespace, "ext").Int64Attribute("cy");
        long? childXEmu = transform.Child(DrawingNamespace, "chOff").Int64Attribute("x");
        long? childYEmu = transform.Child(DrawingNamespace, "chOff").Int64Attribute("y");
        long? childWidthEmu = transform.Child(DrawingNamespace, "chExt").Int64Attribute("cx");
        long? childHeightEmu = transform.Child(DrawingNamespace, "chExt").Int64Attribute("cy");
        if (!groupXEmu.HasValue || !groupYEmu.HasValue || !groupWidthEmu.HasValue || !groupHeightEmu.HasValue ||
            !childXEmu.HasValue || !childYEmu.HasValue || !childWidthEmu.HasValue || !childHeightEmu.HasValue ||
            childWidthEmu.Value == 0L || childHeightEmu.Value == 0L) {
            return;
        }

        double childX = PptCore.PowerPointUnits.ToPoints(childXEmu.Value);
        double childY = PptCore.PowerPointUnits.ToPoints(childYEmu.Value);
        double scaleX = groupWidth / PptCore.PowerPointUnits.ToPoints(childWidthEmu.Value);
        double scaleY = groupHeight / PptCore.PowerPointUnits.ToPoints(childHeightEmu.Value);
        x = groupX + (x - childX) * scaleX;
        y = groupY + (y - childY) * scaleY;
        width *= scaleX;
        height *= scaleY;
    }

}
