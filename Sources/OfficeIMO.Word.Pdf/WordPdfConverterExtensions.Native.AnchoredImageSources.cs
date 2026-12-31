using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Projects a rectangular source picture without emitting it or changing story admission.
    /// The caller retains a stable original-source identity across deferred materializations.
    /// </summary>
    private static bool TryPrepareNativeAnchoredImageItem(object sourceIdentity, WordImage image,
        byte[] bytes, double width, double height, WordSection? section,
        global::OfficeIMO.OfficePageSize pageSize, global::OfficeIMO.OfficeInsets margins, WordPdfExportOptions? options,
        string source, out PdfCore.PdfCanvasAnchoredImageItem? item, out string? unsupportedReason, bool runningStory = false) {
        item = null;
        unsupportedReason = null;
        OfficeXmlNode drawing = GetNativeFloatingPictureNode(image);
        if (drawing.IsNone ||
            !TryResolveNativeAnchoredImageSource(image.Document, drawing, section, pageSize, margins, width, height,
                out WordDrawingLayoutInfo layout, out NativeAnchoredImagePlacement placement,
                out PdfCore.PdfImageTextExclusion? exclusion, out unsupportedReason)) return false;

        if (exclusion?.Polygon == null && layout.WrapKind is WordDrawingWrapKind.Tight or WordDrawingWrapKind.Through)
            RecordNativeImageWrapApproximation(options, drawing, source, "The picture uses rectangular wrapping because its outline is unusually detailed.");
        var content = new PdfCore.PdfPageCanvas();
        PdfCore.PdfImageStyle imageStyle = CreateNativeImageStyle(image, options, source);
        string? linkUri = GetNativeImageLink(image);
        string? linkContents = linkUri != null && !string.IsNullOrWhiteSpace(image.AltText) ? image.AltText : null;
        bool behindText = IsNativeBehindText(layout);
        double rotation = GetNativeDrawingRotation(image.DrawingNode().Child(WordXml.Wp, "anchor").Child(WordXml.A, "graphic")
            .Child(WordXml.A, "graphicData").Child(WordXml.Pic, "pic").Child(WordXml.Pic, "spPr"));
        bool turned = rotation != 0D && exclusion != null;
        // Wrapped text keeps clear of the picture; in a header or footer it stays in the story's layer, under the body.
        if (behindText || runningStory || turned)
            content.Image(bytes, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), style: imageStyle,
                    linkUri: linkUri, linkContents: linkContents);
        else
            content.ForegroundImage(bytes, 0D, 0D, width, height,
                zOrder: layout.RelativeHeight, style: imageStyle, linkUri: linkUri, linkContents: linkContents);
        IReadOnlyList<PdfCore.PdfCanvasItem> paint = content.Items;
        if (turned) {
            // The picture's style turns it in its stored frame.
            PdfCore.PdfAnchoredImagePosition position = AlignNativeTurnedPicture(placement.ToPosition(margins.Left.ToPoints()), layout, width, height, rotation);
            item = CreateNativeTurnedAnchorItem(sourceIdentity, paint, width, height, position, KeepTextClearOfTurnedCorners(exclusion!, width, height, rotation), rotation,
                items => new PdfCore.PdfCanvasInFrontOfTextItem(items, layout.RelativeHeight));
            return true;
        }
        if (behindText)
            paint = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasBehindTextItem(paint, layout.RelativeHeight) };
        // The story's in-front layer orders it by z-order with the story's other in-front drawings.
        else if (runningStory)
            paint = new PdfCore.PdfCanvasItem[] { new PdfCore.PdfCanvasInFrontOfTextItem(paint, layout.RelativeHeight) };
        item = new PdfCore.PdfCanvasAnchoredImageItem(sourceIdentity, new PdfCore.PdfCanvasBlock(paint),
            width, height, placement.ToPosition(margins.Left.ToPoints()), exclusion);
        return true;
    }

    /// <summary>
    /// Uses one source eligibility decision for running-story admission and actual
    /// descriptor construction. It reads geometry only and never prepares media.
    /// </summary>

    private static bool TryResolveNativeAnchoredImageSource(WordDocument document, OfficeXmlNode drawing, WordSection? section,
        global::OfficeIMO.OfficePageSize pageSize, global::OfficeIMO.OfficeInsets margins, double width, double height,
        out WordDrawingLayoutInfo layout, out NativeAnchoredImagePlacement placement,
        out PdfCore.PdfImageTextExclusion? exclusion, out string? unsupportedReason) {
        placement = default;
        exclusion = null;
        unsupportedReason = null;
        bool legacy = drawing.Is(WordXml.V, "shape");
        OfficeXmlNode anchor = drawing.Child(WordXml.Wp, "anchor");
        if (anchor.IsNone && !legacy || width <= 0D || height <= 0D ||
            !TryReadNativeFloatingPictureLayout(drawing, out layout, document) ||
            !TryResolveNativeAnchoredImageGeometry(document, drawing, layout, section, pageSize, margins, width, height,
                out placement)) {
            layout = null!;
            unsupportedReason = "The picture anchor cannot be resolved in the current page and paragraph frame.";
            return false;
        }
        if (legacy) return TryReadNativeVmlTextBoxExclusion(drawing, ParseNativeVmlStyle(drawing.Attr("style")), out exclusion);
        if (!TryReadNativeAnchoredImageExclusion(anchor, out exclusion, out unsupportedReason)) return false;
        if (exclusion == null) return true;
        OfficeXmlNode picture = anchor.Child(WordXml.A, "graphic").Child(WordXml.A, "graphicData").Child(WordXml.Pic, "pic");
        if (picture.IsNone || layout.IsGroup || GetNativeDrawingOwner(drawing, "tc").Exists && !FloatsInNativeCell(document, drawing) ||
            !drawing.Ancestor(WordXml.W, "txbxContent").IsNone) {
            unsupportedReason = "Grouped and text-box picture wrapping, and wrapping outside the paragraph of a simple table cell, is outside the supported picture wrapping.";
            return false;
        }
        // A wrap polygon already encloses the picture's effects; rectangular wrapping adds the effect extent.
        if (exclusion.Polygon == null) exclusion = AddNativeEffectExtentToExclusion(anchor, exclusion);
        return true;
    }

    /// <summary>
    /// Reads how text wraps around a drawing. Word takes the distances to the text from the anchor and ignores those on the
    /// wrapping element.
    /// </summary>

    private static bool TryReadNativeAnchoredImageExclusion(OfficeXmlNode anchor,
        out PdfCore.PdfImageTextExclusion? exclusion, out string? unsupportedReason) {
        exclusion = null;
        unsupportedReason = null;
        if (anchor.Elements().Count(child => child.Is(WordXml.Wp, "wrapNone") || child.Is(WordXml.Wp, "wrapSquare") ||
                child.Is(WordXml.Wp, "wrapTopAndBottom") || child.Is(WordXml.Wp, "wrapTight") || child.Is(WordXml.Wp, "wrapThrough")) != 1) {
            unsupportedReason = "The picture must declare exactly one wrapping primitive.";
            return false;
        }
        if (!anchor.Child(WordXml.Wp, "wrapNone").IsNone) return true;
        OfficeXmlNode wrapping;
        PdfCore.PdfImageTextWrapKind kind;
        PdfCore.PdfImageTextWrapSide side;
        List<(double X, double Y)>? polygon = null;
        if (anchor.Child(WordXml.Wp, "wrapSquare") is { IsNone: false } square) {
            wrapping = square;
            kind = PdfCore.PdfImageTextWrapKind.Square;
            if (!TryReadNativeImageWrapSide(square, out side)) {
                unsupportedReason = "The square wrapping side is missing or invalid.";
                return false;
            }
        } else if (anchor.Child(WordXml.Wp, "wrapTopAndBottom") is { IsNone: false } topBottom) {
            wrapping = topBottom;
            kind = PdfCore.PdfImageTextWrapKind.TopAndBottom;
            side = PdfCore.PdfImageTextWrapSide.BothSides;
        } else {
            wrapping = anchor.Child(WordXml.Wp, "wrapTight") is { IsNone: false } tight ? tight : anchor.Child(WordXml.Wp, "wrapThrough");
            kind = wrapping.Is(WordXml.Wp, "wrapTight") ? PdfCore.PdfImageTextWrapKind.Tight : PdfCore.PdfImageTextWrapKind.Through;
            if (!TryReadNativeImageWrapSide(wrapping, out side)) {
                unsupportedReason = "The wrapping side is missing or invalid.";
                return false;
            }
            if (!TryReadNativeWrapPolygon(wrapping.Child(WordXml.Wp, "wrapPolygon"), out polygon)) {
                unsupportedReason = "The wrap polygon is missing or has fewer than three points.";
                return false;
            }
            if (polygon == null) kind = PdfCore.PdfImageTextWrapKind.Square;
        }
        if (!TryReadNativeImageWrapDistance(anchor, "distT", out double top) ||
            !TryReadNativeImageWrapDistance(anchor, "distB", out double bottom)) {
            unsupportedReason = "The anchor has invalid top or bottom text distances.";
            return false;
        }
        double left = 0D, right = 0D;
        if (kind != PdfCore.PdfImageTextWrapKind.TopAndBottom &&
            (!TryReadNativeImageWrapDistance(anchor, "distL", out left) ||
             !TryReadNativeImageWrapDistance(anchor, "distR", out right))) {
            unsupportedReason = "The anchor has invalid left or right text distances.";
            return false;
        }
        exclusion = new PdfCore.PdfImageTextExclusion(kind, side, left, top, right, bottom, polygon);
        return true;
    }

    private static bool TryReadNativeImageWrapSide(OfficeXmlNode wrapping, out PdfCore.PdfImageTextWrapSide side) {
        switch (ReadNativeImageWrapAttribute(wrapping, "wrapText")) {
            case "bothSides": side = PdfCore.PdfImageTextWrapSide.BothSides; return true;
            case "left": side = PdfCore.PdfImageTextWrapSide.Left; return true;
            case "right": side = PdfCore.PdfImageTextWrapSide.Right; return true;
            case "largest": side = PdfCore.PdfImageTextWrapSide.Largest; return true;
            default: side = default; return false;
        }
    }

    /// <summary>
    /// Word stores wrap polygon points in a 21600 by 21600 space over the picture's extent, and the
    /// points may lie outside it when the polygon encloses the picture's effects.
    /// </summary>
    private static bool TryReadNativeWrapPolygon(OfficeXmlNode source, out List<(double X, double Y)>? polygon) {
        polygon = null;
        if (source.IsNone) return false;
        var points = new List<(double X, double Y)>();
        foreach (OfficeXmlNode point in source.Elements()) {
            if (!point.Is(WordXml.Wp, "start") && !point.Is(WordXml.Wp, "lineTo")) continue;
            if (!long.TryParse(ReadNativeImageWrapAttribute(point, "x"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long x) ||
                !long.TryParse(ReadNativeImageWrapAttribute(point, "y"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long y)) return false;
            if (points.Count >= 4096) return true; // Use the rectangular exclusion for an unusually detailed outline.
            points.Add((x / 21600D, y / 21600D));
        }
        // The closing point repeats the start.
        if (points.Count > 1 && points[0] == points[points.Count - 1]) points.RemoveAt(points.Count - 1);
        if (points.Count < 3) return false;
        polygon = points;
        return true;
    }

    /// <summary>Word keeps text clear of a drawing's effect extent as well as its wrap distances.</summary>

    private static PdfCore.PdfImageTextExclusion AddNativeEffectExtentToExclusion(OfficeXmlNode anchor, PdfCore.PdfImageTextExclusion exclusion) {
        if (anchor.Child(WordXml.Wp, "effectExtent") is not { IsNone: false } extent) return exclusion;
        static double Points(long? value) => Math.Max(0L, value ?? 0L) / 12700D;
        return new PdfCore.PdfImageTextExclusion(exclusion.Kind, exclusion.Side,
            exclusion.DistanceLeft + Points(extent.Int64Attr("l")), exclusion.DistanceTop + Points(extent.Int64Attr("t")),
            exclusion.DistanceRight + Points(extent.Int64Attr("r")), exclusion.DistanceBottom + Points(extent.Int64Attr("b")),
            exclusion.Polygon);
    }

    /// <summary>
    /// Word paints a wrapped drawing by z-order whatever its behindDoc flag; only a drawing that
    /// does not wrap text goes behind the text.
    /// </summary>
    private static bool IsNativeBehindText(WordDrawingLayoutInfo layout) =>
        layout.BehindDocument && layout.WrapKind == WordDrawingWrapKind.None;

    /// <summary>Reads optional source markup without turning an absent attribute into an exception.</summary>

    private static string? ReadNativeImageWrapAttribute(OfficeXmlNode source, string name) =>
        source.Attributes().Where(attribute => attribute.NamespaceUri == string.Empty && attribute.LocalName == name)
            .Select(attribute => attribute.Value).FirstOrDefault();

    /// <summary>
    /// Converts one explicit unsigned EMU distance using the source format's units. Word stores a distance slightly below
    /// zero as a wrapped unsigned number, such as 4294967294 for a straight line. It keeps no text away. Without a distance,
    /// text stays an eighth of an inch away at the sides.
    /// </summary>
    private static bool TryReadNativeImageWrapDistance(OfficeXmlNode source, string name, out double points) {
        points = 0D;
        string? stored = ReadNativeImageWrapAttribute(source, name);
        if (stored == null) {
            points = name is "distL" or "distR" ? 9D : 0D;
            return true;
        }
        if (!uint.TryParse(stored, NumberStyles.Integer,
                CultureInfo.InvariantCulture, out uint emus)) return false;
        points = emus > int.MaxValue ? 0D : emus / 12700D;
        return true;
    }

}
