using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>A member of a shape group that holds text, with its place inside the group.</summary>
    private readonly record struct NativeGroupTextBox(WordDocument Document, OfficeXmlNode Shape, double X, double Y, double Width, double Height, double Outline) {
        internal OfficeXmlNode Content => Shape.Child(WordXml.Wps, "txbx").WChild("txbxContent");
        internal OfficeXmlNode Body => Shape.Child(WordXml.Wps, "bodyPr");

        internal bool Overlaps(double x, double y, double width, double height) =>
            x < X + Width - .05D && x + width > X + .05D && y < Y + Height - .05D && y + height > Y + .05D;
    }

    /// <summary>Lays out the text of a group member in the member's own coordinates.</summary>
    private delegate IReadOnlyList<PdfCore.PdfCanvasItem> NativeGroupTextPainter(NativeGroupTextBox box);

    /// <summary>Stands in where only the group's placement is asked for, so that the answer is the one painting gives.</summary>
    private static readonly NativeGroupTextPainter SkipNativeGroupText = _ => Array.Empty<PdfCore.PdfCanvasItem>();

    private static NativeGroupTextPainter? CreateNativeGroupTextPainter(INativePdfFlow pdf, WordParagraph paragraph,
        Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering notes, WordPdfExportOptions? options,
        NativeDocumentDefaults defaults, NativeFontMap fontMap) {
        if ((paragraph.GetBodySection() ?? defaults.RunningContentSection) is not { } section) return null;
        defaults = defaults with { ShapeGroupIsDrawn = true };
        return box => {
            if (!TryGetNativeGroupTextFrame(box, out double left, out double top, out double width, out double height)) return Array.Empty<PdfCore.PdfCanvasItem>();
            IReadOnlyList<WordParagraph> inner = GetNativeTextBoxContentParagraphs(box.Document, box.Content);
            IReadOnlyList<PdfCore.IPdfBlock> blocks = pdf.CaptureBlocks(builder => RenderNativeTextBoxFrameContent(builder,
                pdf.PageSize, section, inner, getMarker, notes, options, defaults, fontMap, width));
            var canvas = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            if (blocks.Count > 0)
                canvas.PlacedFlow(blocks, left, top, width, height, 0D, 0D, box.Width, box.Height,
                    contentAlignment: box.Body.Attr("anchor") switch { "ctr" => .5D, "b" => 1D, _ => 0D });
            return canvas.Items;
        };
    }

    private static void AddNativeGroupTexts(PdfCore.PdfPageCanvas canvas, IReadOnlyList<NativeGroupTextBox>? texts, NativeGroupTextPainter? painter) {
        if (texts == null || painter == null) return;
        foreach (NativeGroupTextBox box in texts) {
            IReadOnlyList<PdfCore.PdfCanvasItem> items = painter(box);
            if (items.Count > 0) canvas.Effect(OfficeTransform.Translate(box.X, box.Y), 1D, nested => nested.AddItems(items));
        }
    }

    /// <summary>
    /// The rectangle a group member sets its text in, when a frame lays that text out as Word does: level lines in an
    /// upright rectangle of ordinary paragraphs.
    /// </summary>
    private static bool TryGetNativeGroupTextFrame(NativeGroupTextBox box, out double left, out double top, out double width, out double height) {
        left = top = width = height = 0D;
        OfficeXmlNode properties = box.Shape.Child(WordXml.Wps, "spPr"), geometry = properties.Child(WordXml.A, "prstGeom");
        OfficeXmlNode transform = properties.Child(WordXml.A, "xfrm"), body = box.Body, content = box.Content;
        if (content.IsNone || geometry.Attr("prst") is not ("rect" or "roundRect") || !HasNativePlainCornerAdjustment(geometry) ||
            transform.Int32Attr("rot") is > 0 or < 0 || WordXml.ParseBoolean(transform.Attr("flipH")) == true ||
            WordXml.ParseBoolean(transform.Attr("flipV")) == true || body.Int32Attr("rot") is > 0 or < 0 ||
            body.Attr("vert") is { } vertical && vertical != "horz" || body.Attr("wrap") == "none" || body.Int32Attr("numCol") is > 1 ||
            content.HasDescendant(WordXml.W, "txbxContent") || content.ModelDescendants("tbl").Any()) return false;
        double corner = GetNativePlacedTextBoxCornerRadius(properties, box.Width, box.Height) * 0.29289D + box.Outline;
        double Inset(string name, int fallback) => (body.Int32Attr(name) ?? fallback) / 12700D + corner;
        left = Inset("lIns", 91440);
        top = Inset("tIns", 45720);
        width = box.Width - left - Inset("rIns", 91440);
        height = box.Height - top - Inset("bIns", 45720);
        return left >= 0D && top >= 0D && width > 0D && height > 0D &&
            CanLayOutNativePlacedTextBoxContent(content, GetNativeTextBoxContentParagraphs(box.Document, content), width);
    }
}
