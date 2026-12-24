using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private readonly record struct NativeAnchoredImagePlacement(double X, double Y, bool MarginX, bool ParagraphY, bool FirstLineY);

    /// <summary>Shares supported picture-anchor geometry between running-story admission and emission.</summary>
    private static bool TryResolveNativeAnchoredImagePlacement(WordDocument document, OfficeXmlNode drawing,
        WordDrawingLayoutInfo layout, WordSection? section, global::OfficeIMO.OfficePageSize pageSize, global::OfficeIMO.OfficeInsets margins,
        double width, double height, out NativeAnchoredImagePlacement placement) {
        placement = default;
        if (layout.WrapKind != WordDrawingWrapKind.None || width <= 0D || height <= 0D) return false;
        return TryResolveNativeAnchoredImageGeometry(document, drawing, layout, section, pageSize, margins, width, height,
            out placement);
    }

    /// <summary>
    /// Resolves source anchor geometry independently of the wrapping admission policy. A straight line has no extent
    /// across it, so one of the two lengths can be zero.
    /// </summary>
    private static bool TryResolveNativeAnchoredImageGeometry(WordDocument document, OfficeXmlNode drawing,
        WordDrawingLayoutInfo layout, WordSection? section, global::OfficeIMO.OfficePageSize pageSize, global::OfficeIMO.OfficeInsets margins,
        double width, double height, out NativeAnchoredImagePlacement placement) {
        placement = default;
        if (layout.Placement != WordDrawingPlacementKind.Anchored ||
            width < 0D || height < 0D || width == 0D && height == 0D || double.IsNaN(width) || double.IsInfinity(width) ||
            double.IsNaN(height) || double.IsInfinity(height)) return false;
        bool marginX = layout.HorizontalRelativeFrom is "margin" or "column";
        bool marginY = layout.VerticalRelativeFrom == "margin";
        // A line-relative position is measured from the top of the line holding the anchor. The paragraph top is
        // the nearest edge the flow exposes, and it is the same edge only when the anchor is known to sit on the
        // first line. Content before the anchor can wrap or break onto a later line, which the flow cannot locate.
        // A wrapping picture moves text by its position, so it needs the exact line. A picture without wrapping
        // moves nothing: measured from the paragraph top it is off by the lines before the anchor, while flowing
        // it would push the following text down by its whole height.
        if (layout.VerticalRelativeFrom == "line" && layout.WrapKind != WordDrawingWrapKind.None &&
            HasNativeLineContentBefore(document, drawing)) return false;
        bool paragraphY = layout.VerticalRelativeFrom is "paragraph" or "line";
        if ((marginX || marginY || layout.HorizontalRelativeFrom is "leftMargin" or "rightMargin" ||
            layout.VerticalRelativeFrom is "topMargin" or "bottomMargin") && section == null) return false;
        // A flowing multi-column position needs the actual column chosen by pagination. In a table the cell is the column.
        if (layout.HorizontalRelativeFrom == "column" && drawing.Ancestor(WordXml.W, "tc").IsNone && section?.Node().WChild("cols") is { IsNone: false } columns &&
            (WordXml.ParseInt16(columns.WAttr("num")) > 1 || columns.Elements().Count() > 1)) return false;
        string? horizontal = marginX ? "margin" : layout.HorizontalRelativeFrom;
        string? vertical = paragraphY ? "paragraph" : layout.VerticalRelativeFrom;
        if (!TryGetNativeGroupAxis(horizontal, layout.HorizontalOffsetPoints, layout.HorizontalAlignment,
                pageSize.Width.ToPoints(), margins.Left.ToPoints(), margins.Right.ToPoints(), width, false, out double x, drawing.Child(WordXml.Wp, "anchor")) ||
            !TryGetNativeGroupAxis(vertical, layout.VerticalOffsetPoints, layout.VerticalAlignment,
                pageSize.Height.ToPoints(), margins.Top.ToPoints(), margins.Bottom.ToPoints(), height, true, out double y)) return false;
        placement = new NativeAnchoredImagePlacement(x, y, marginX, paragraphY, layout.VerticalRelativeFrom == "line");
        return true;
    }

    /// <summary>
    /// True when anything that takes up line space comes before the anchor in its paragraph: text, tabs, symbols,
    /// line breaks or inline objects. Only an anchor with none of these is known to be on the first line.
    /// Hidden runs are skipped by the same rule the renderer uses, because they produce no line content. Deleted
    /// text takes up line space only in a view that draws revision markup.
    /// </summary>
    private static bool HasNativeLineContentBefore(WordDocument document, OfficeXmlNode drawing) {
        OfficeXmlNode paragraph = drawing.Ancestor(WordXml.W, "p");
        if (paragraph.IsNone) return false;
        bool deletedTextShown = ShowsNativeRevisionMarkup;
        foreach (OfficeXmlNode element in paragraph.DescendantElements()) {
            if (element == drawing) return false;
            if (((element.IsW("t") || deletedTextShown && element.IsW("delText")) && element.InnerText.Length > 0 ||
                element.IsW("cr") || element.IsW("br") && element.WAttr("type") is null or "textWrapping" ||
                element.IsW("tab") && element.Parent.IsW("r") || element.IsW("ptab") || element.IsW("sym") ||
                element.IsW("noBreakHyphen") || element.IsW("object") || element.Is(WordXml.Wp, "inline")) &&
                !IsNativeHiddenRunContent(document, element)) return true;
        }
        return false;
    }

    /// <summary>Retains picture anchors and supported rectangular wrapping on their source paragraph.</summary>
    private static bool TryAddNativeAnchoredImage(INativePdfFlow pdf, WordImage image, byte[] bytes,
        double width, double height, PdfCore.PdfParagraphStyle style, PdfCore.PdfPageCanvas? target,
        WordParagraph? paragraph, WordPdfExportOptions? options, string source, WordSection? anchorSection = null,
        bool runningStory = false) {
        OfficeXmlNode drawing = image.DrawingNode();
        if (drawing.Child(WordXml.Wp, "anchor").IsNone ||
            !WordConverterNodes.TryReadDrawingLayout(drawing, out WordDrawingLayoutInfo layout))
            return false;

        WordSection? section = paragraph?.GetBodySection() ?? anchorSection;
        global::OfficeIMO.OfficeInsets margins = section == null ? global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(0D))
            : layout.WrapKind == WordDrawingWrapKind.None ? GetNativeMargins(section, options)
            : GetNativeMargins(section, options, (0D, 0D));
        if (layout.WrapKind != WordDrawingWrapKind.None) {
            // Visible run views retain their original source children, so the
            // drawing identity is stable across deferred story materializations.
            if (!TryPrepareNativeAnchoredImageItem(drawing, image, bytes, width, height, section,
                    pdf.PageSize, margins, options, source, out PdfCore.PdfCanvasAnchoredImageItem? wrapped,
                    out string? unsupportedReason, runningStory)) {
                RecordNativeImageWrapApproximation(options, drawing, source,
                    "The wrapped picture was placed in document flow. " + unsupportedReason);
                return false;
            }
            PdfCore.PdfPageCanvas wrappedCanvas = target ?? new PdfCore.PdfPageCanvas();
            if (target == null && style.AnchoredCanvas != null) wrappedCanvas.AddItems(style.AnchoredCanvas.Items);
            wrappedCanvas.AddItems(new PdfCore.PdfCanvasItem[] { wrapped! });
            if (target == null) style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(wrappedCanvas.Items);
            PdfCore.PdfAnchoredImagePosition position = wrapped!.Position;
            RecordNativeWrappedImagePageClipping(options, drawing, source, pdf.PageSize,
                width, height, position);
            return true;
        }

        if (!TryResolveNativeAnchoredImagePlacement(image.Document, drawing, layout, section, pdf.PageSize, margins, width, height,
                out NativeAnchoredImagePlacement placement)) return false;
        ReportNativeLineRelativeApproximation(image.Document, drawing, layout, options, source, "picture");

        var imageCanvas = new PdfCore.PdfPageCanvas();
        PdfCore.PdfImageStyle imageStyle = CreateNativeImageStyle(image, options, source);
        string? linkUri = GetNativeImageLink(image);
        string? linkContents = linkUri != null && !string.IsNullOrWhiteSpace(image.AltText) ? image.AltText : null;
        // Effects retain signed producer offsets without weakening the public canvas coordinate contract.
        // A header or footer story keeps its in-front pictures in its own layer, which paints under the body.
        bool behindText = IsNativeBehindText(layout);
        bool storyLayer = runningStory && !behindText;
        imageCanvas.Effect(OfficeTransform.Translate(placement.X, placement.Y), 1D, content => {
            if (behindText || storyLayer)
                content.Image(bytes, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), style: imageStyle,
                    linkUri: linkUri, linkContents: linkContents);
            else
                content.ForegroundImage(bytes, 0D, 0D, width, height,
                    zOrder: layout.RelativeHeight, style: imageStyle, linkUri: linkUri, linkContents: linkContents);
        });
        IReadOnlyList<PdfCore.PdfCanvasItem> items = imageCanvas.Items;
        if (placement.MarginX) items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasMarginAnchorItem(items, margins.Left.ToPoints()) };
        if (placement.ParagraphY) items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasParagraphAnchorItem(items, placement.FirstLineY) };
        if (behindText) items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasBehindTextItem(items, layout.RelativeHeight) };
        else if (storyLayer) items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasInFrontOfTextItem(items, layout.RelativeHeight) };
        PdfCore.PdfPageCanvas canvas = target ?? new PdfCore.PdfPageCanvas();
        if (target == null && style.AnchoredCanvas != null) canvas.AddItems(style.AnchoredCanvas.Items);
        canvas.AddItems(items);
        if (target == null) style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(canvas.Items);
        if (options != null && (placement.X < 0D || placement.X + width > pdf.PageSize.Width.ToPoints() + 0.001D ||
                !placement.ParagraphY && (placement.Y < 0D || placement.Y + height > pdf.PageSize.Height.ToPoints() + 0.001D)))
            AddNativeExportWarning(options, "native-anchored-image-clipped", source,
                "The anchored image extends beyond the page; the page boundary clips its visible appearance.");
        return true;
    }

    /// <summary>Reports a line-relative object placed from the paragraph top while content precedes its anchor.</summary>
    private static void ReportNativeLineRelativeApproximation(WordDocument document, OfficeXmlNode drawing, WordDrawingLayoutInfo layout,
        WordPdfExportOptions? options, string source, string kind) {
        if (options != null && layout.VerticalRelativeFrom == "line" && HasNativeLineContentBefore(document, drawing))
            AddNativeExportWarning(options, "native-anchored-" + (kind == "picture" ? "image" : kind) + "-line-approximated", source,
                "The " + kind + " is positioned from its line, which may not be the paragraph's first line; it is placed from the paragraph top.");
    }
}
