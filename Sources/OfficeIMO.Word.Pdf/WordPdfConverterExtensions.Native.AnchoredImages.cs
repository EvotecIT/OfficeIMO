using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private readonly record struct NativeAnchoredImagePlacement(double X, double Y, bool MarginX, bool ParagraphY, bool FirstLineY, int LineCharacter, bool FollowsLine,
        PdfCore.PdfVerticalMarginAnchor? VerticalMargins = null, PdfCore.PdfTextColumnAnchor? Column = null) {
        internal PdfCore.PdfAnchoredImagePosition ToPosition(double marginLeft) =>
            new(X, Y, MarginX, marginLeft, ParagraphY, FirstLineY, FollowsLine, VerticalMargins, Column);
    }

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
        // A line-relative position is measured from the top of the line holding the anchor, which the finished lines
        // give. A wrapping picture moves those lines by its position, so it is only placed from the first one.
        if (layout.VerticalRelativeFrom == "line" && layout.WrapKind != WordDrawingWrapKind.None &&
            HasNativeLineContentBefore(document, drawing)) return false;
        bool paragraphY = layout.VerticalRelativeFrom is "paragraph" or "line";
        if ((marginX || marginY || layout.HorizontalRelativeFrom is "leftMargin" or "rightMargin" ||
            layout.VerticalRelativeFrom is "topMargin" or "bottomMargin") && section == null) return false;
        string? horizontal = marginX ? "margin" : layout.HorizontalRelativeFrom;
        string? vertical = paragraphY ? "paragraph" : layout.VerticalRelativeFrom;
        if (!TryGetNativeGroupAxis(horizontal, layout.HorizontalOffsetPoints, layout.HorizontalAlignment,
                pageSize.Width.ToPoints(), margins.Left.ToPoints(), margins.Right.ToPoints(), width, false, out double x, drawing.Child(WordXml.Wp, "anchor")) ||
            !TryGetNativeGroupAxis(vertical, layout.VerticalOffsetPoints, layout.VerticalAlignment,
                pageSize.Height.ToPoints(), margins.Top.ToPoints(), margins.Bottom.ToPoints(), height, true, out double y)) return false;
        placement = new NativeAnchoredImagePlacement(x, y, marginX, paragraphY, layout.VerticalRelativeFrom == "line",
            layout.WrapKind == WordDrawingWrapKind.None ? GetNativeAnchorLineCharacter(document, drawing) : 0, FollowsNativeLine(document, drawing, layout),
            CreateNativeVerticalMarginAnchor(vertical, layout.VerticalOffsetPoints.HasValue ? null : layout.VerticalAlignment, margins),
            CreateNativeTextColumnAnchor(drawing, layout, section, pageSize, margins));
        return true;
    }

    /// <summary>
    /// In a section with several columns, pagination finds the column that a column-relative position is measured from. In a
    /// table cell the cell is the column, and a header or footer spans the margins.
    /// </summary>
    private static PdfCore.PdfTextColumnAnchor? CreateNativeTextColumnAnchor(OfficeXmlNode drawing, WordDrawingLayoutInfo layout,
        WordSection? section, global::OfficeIMO.OfficePageSize pageSize, global::OfficeIMO.OfficeInsets margins) =>
        layout.HorizontalRelativeFrom != "column" || section == null || !HasNativeMultipleColumns(section) || GetNativeDrawingOwner(drawing, "tc").Exists ? null
            : new(layout.HorizontalOffsetPoints.HasValue ? 0D : layout.HorizontalAlignment switch { "center" => .5D, "right" => 1D, _ => 0D },
                pageSize.Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints());

    /// <summary>
    /// A drawing placed from the top or bottom margin, or between them, follows the margins that a tall header or footer
    /// leaves on its page.
    /// </summary>
    private static PdfCore.PdfVerticalMarginAnchor? CreateNativeVerticalMarginAnchor(string? reference, string? alignment, global::OfficeIMO.OfficeInsets margins) {
        (double Top, double Bottom) shares = (reference, alignment) switch {
            ("margin", "center") => (.5D, -.5D),
            ("margin", "bottom") => (0D, -1D),
            ("margin", _) => (1D, 0D),
            ("topMargin", "center") => (.5D, 0D),
            ("topMargin", "bottom") => (1D, 0D),
            ("bottomMargin", "center") => (0D, -.5D),
            ("bottomMargin", "bottom") => (0D, 0D),
            ("bottomMargin", _) => (0D, -1D),
            _ => (0D, 0D)
        };
        return shares == (0D, 0D) ? null : new(shares.Top, shares.Bottom, margins.Top.ToPoints(), margins.Bottom.ToPoints());
    }

    private static IReadOnlyList<PdfCore.PdfCanvasItem> FollowNativeVerticalMargins(IReadOnlyList<PdfCore.PdfCanvasItem> items, PdfCore.PdfVerticalMarginAnchor? anchor) =>
        anchor == null ? items : new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasVerticalMarginAnchorItem(items, anchor) };

    /// <summary>
    /// Up to Word 2010 layout the column of a drawing starts where the line holding its anchor does, beside the drawings
    /// before it. That is only known for an anchor on the first line of its paragraph.
    /// </summary>
    private static bool FollowsNativeLine(WordDocument document, OfficeXmlNode drawing, WordDrawingLayoutInfo layout) =>
        layout.HorizontalRelativeFrom == "column" && !UsesModernNativeWordLayout(document) && GetNativeDrawingOwner(drawing, "tc").IsNone &&
        !HasNativeLineContentBefore(document, drawing);

    /// <summary>
    /// True when anything that takes up line space comes before the anchor in its paragraph: text, tabs, symbols,
    /// line breaks or inline objects. Only an anchor with none of these is known to be on the first line.
    /// Hidden runs are skipped by the same rule the renderer uses, because they produce no line content, as does an
    /// optional hyphen away from the end of its line. Deleted
    /// text takes up line space only in a view that draws revision markup.
    /// </summary>
    private static bool HasNativeLineContentBefore(WordDocument document, OfficeXmlNode drawing) =>
        EnumerateNativeAnchorLineContent(document, drawing).TakeWhile(item => !item.AfterAnchor).Any(item => !item.Element.IsW("softHyphen"));

    /// <summary>
    /// The paragraph's content that takes up line space, in order: of alternatives the one that is drawn, and of fields the
    /// result. Text inside another drawing belongs to that drawing.
    /// </summary>
    private static IEnumerable<(OfficeXmlNode Element, bool AfterAnchor)> EnumerateNativeLineContent(WordDocument document, OfficeXmlNode drawing) {
        drawing = GetNativeSourceDrawing(drawing);
        OfficeXmlNode paragraph = drawing.Ancestor(WordXml.W, "p");
        if (paragraph.IsNone) yield break;
        bool deletedTextShown = ShowsNativeRevisionMarkup, after = false, shown = true;
        IReadOnlyList<OfficeXmlNode>? visibleChildren = null;
        var fieldVisibility = WordConverterNodes.FieldVisibilityForParagraph(paragraph);
        foreach (OfficeXmlNode element in WordStoryContent.Descendants(paragraph, traverseOpaqueWrappers: true)) {
            if (element == drawing) after = true;
            if (element.IsW("r") && element.Ancestor(WordXml.W, "p") == paragraph)
                shown = fieldVisibility.GetVisibleRunNode(element, out visibleChildren).Exists;
            // A run can hold the code of a field beside its result.
            if (shown && (visibleChildren == null || visibleChildren.Contains(element) || element.Ancestors().Any(visibleChildren.Contains)) && ((element.IsW("t") || deletedTextShown && element.IsW("delText")) && element.InnerText.Length > 0 ||
                IsNativeLineBreak(element) ||
                element.IsW("tab") && element.Parent.IsW("r") || element.IsW("ptab") ||
                element.IsW("sym") && TryMapNativeSymbol(element, out _) ||
                element.IsW("noBreakHyphen") || element.IsW("softHyphen") || element.IsW("object") || element.Is(WordXml.Wp, "inline")) &&
                element.Ancestor(WordXml.W, "p") == paragraph &&
                // A ruby's annotation stands above its base text and takes no place in the line.
                element.Ancestor(WordXml.W, "rt").IsNone &&
                // Text that a tracked change removed or moved away is not there without its markup.
                (deletedTextShown || element.Ancestor(WordXml.W, "del").IsNone && element.Ancestor(WordXml.W, "moveFrom").IsNone) &&
                !IsNativeHiddenRunContent(document, element)) yield return (element, after);
        }
    }

    /// <summary>
    /// The same content with its text. A header or footer with page fields draws their values for the page and not the stored
    /// results, and holds what its projection keeps.
    /// </summary>
    private static IEnumerable<(OfficeXmlNode Element, string Text, bool AfterAnchor)> EnumerateNativeAnchorLineContent(WordDocument document, OfficeXmlNode drawing) {
        drawing = GetNativeSourceDrawing(drawing);
        OfficeXmlNode paragraph = drawing.Ancestor(WordXml.W, "p");
        var projected = new List<(OfficeXmlNode Run, string Text, bool IsField, OfficeXmlNode SourceChild, PdfCore.PdfPageNumberStyle? FieldStyle)>();
        if (NativeRunningContentScope.Value is { } context && paragraph.Exists &&
            TryBuildNativeHeaderFooterParagraphText(document.ParagraphView(paragraph), out _, out _, projected, context)) {
            bool after = false;
            foreach (var item in projected) {
                OfficeXmlNode child = item.SourceChild;
                if (item.IsField || child.IsW("t")) {
                    if (item.Text.Length > 0) yield return (child, item.Text, after);
                } else if (child.IsW("tab") || child.IsW("ptab") || child.IsW("sym") || child.IsW("noBreakHyphen") || child.IsW("softHyphen"))
                    yield return (child, item.Text, after);
                else if (child.IsW("br") || child.IsW("cr")) {
                    if (IsNativeLineBreak(child)) yield return (child, string.Empty, after);
                } else if (child == drawing || drawing.Ancestors().Contains(child)) after = true;
                else if (child.HasDescendant(WordXml.Wp, "inline")) yield return (child, string.Empty, after);
            }
            yield break;
        }
        foreach ((OfficeXmlNode element, bool afterAnchor) in EnumerateNativeLineContent(document, drawing)) {
            string text = element.IsW("t") || element.IsW("delText") ? element.InnerText : string.Empty;
            if (element.IsW("sym")) TryMapNativeSymbol(element, out text);
            yield return (element, text, afterAnchor);
        }
    }

    private static bool IsNativeLineBreak(OfficeXmlNode element) =>
        element.IsW("cr") || element.IsW("br") && element.WAttr("type") is null or "textWrapping";

    /// <summary>
    /// The visible character on whose line the anchor stands: the one before it, or the one after it when a space or a
    /// line break separates the anchor from the text before it. Zero when nothing visible comes before the anchor.
    /// After a line break only spaces can follow on the anchor's line, so the next character is always on it.
    /// </summary>
    private static int GetNativeAnchorLineCharacter(WordDocument document, OfficeXmlNode drawing) {
        int character = 0;
        bool separated = false, startsLine = false;
        foreach ((OfficeXmlNode element, string text, bool afterAnchor) in EnumerateNativeAnchorLineContent(document, drawing)) {
            bool space = element.IsW("tab") || element.IsW("ptab");
            if (afterAnchor) return startsLine || separated && !space && !(text.Length > 0 && char.IsWhiteSpace(text[0])) ? character + 1 : character;
            if (space) separated = true;
            else if (text.Length == 0) { character++; separated = startsLine = IsNativeLineBreak(element); }
            else {
                // The font of a symbol can draw as one code what is a surrogate pair in Unicode.
                int visible = text.Count(value => !char.IsWhiteSpace(value) && !char.IsLowSurrogate(value));
                character += visible;
                startsLine &= visible == 0;
                separated = char.IsWhiteSpace(text[text.Length - 1]);
            }
        }
        return separated && character > 0 ? character + 1 : character;
    }

    /// <summary>Keeps drawings with the line that holds their anchor, in case the paragraph continues on another page.</summary>
    private static void SetNativeAnchorCharacter(IReadOnlyList<PdfCore.PdfCanvasItem> items, int character) {
        foreach (PdfCore.PdfCanvasItem item in items) item.AnchorCharacter = character;
    }

    /// <summary>Keeps the wrapped drawings of a paragraph with the lines that hold their anchors, in case the paragraph continues on another page.</summary>
    private static void SetNativeWrappedAnchorCharacters(WordDocument document, PdfCore.PdfCanvasBlock? canvas) {
        if (canvas == null) return;
        foreach (PdfCore.PdfCanvasAnchoredImageItem item in canvas.Items.OfType<PdfCore.PdfCanvasAnchoredImageItem>())
            if (item.SourceIdentity is OfficeXmlNode { Exists: true } drawing && !drawing.IsW("txbxContent")) item.AnchorCharacter = GetNativeAnchorLineCharacter(document, drawing);
    }

    /// <summary>Retains picture anchors and supported rectangular wrapping on their source paragraph.</summary>
    private static bool TryAddNativeAnchoredImage(INativePdfFlow pdf, WordImage image, byte[] bytes,
        double width, double height, PdfCore.PdfParagraphStyle style, PdfCore.PdfPageCanvas? target,
        WordParagraph? paragraph, WordPdfExportOptions? options, string source, WordSection? anchorSection = null,
        bool runningStory = false) {
        OfficeXmlNode drawing = GetNativeFloatingPictureNode(image);
        if (drawing.IsNone || !TryReadNativeFloatingPictureLayout(drawing, out WordDrawingLayoutInfo layout, image.Document))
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
        IReadOnlyList<PdfCore.PdfCanvasItem> items = FollowNativeVerticalMargins(imageCanvas.Items, placement.VerticalMargins);
        if (placement.MarginX) items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasMarginAnchorItem(items, margins.Left.ToPoints()) { FollowsLine = placement.FollowsLine, Column = placement.Column } };
        if (placement.ParagraphY) items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasParagraphAnchorItem(items, placement.FirstLineY, placement.LineCharacter) };
        if (behindText) items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasBehindTextItem(items, layout.RelativeHeight) };
        else if (storyLayer) items = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasInFrontOfTextItem(items, layout.RelativeHeight) };
        SetNativeAnchorCharacter(items, placement.LineCharacter);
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
}
