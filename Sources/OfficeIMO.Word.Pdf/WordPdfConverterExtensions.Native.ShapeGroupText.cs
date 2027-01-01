using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>Lays out the paragraphs of a group's text box at a width.</summary>
    private delegate IReadOnlyList<PdfCore.IPdfBlock> NativeGroupTextLayout(IReadOnlyList<WordParagraph> paragraphs, double width);

    /// <summary>Stands in where only the group's placement is asked for, so that the answer is the one painting gives.</summary>
    private static readonly NativeGroupTextLayout SkipNativeGroupText = (_, _) => Array.Empty<PdfCore.IPdfBlock>();

    /// <summary>
    /// A group drawn from its own markup, back to front in the group's frame: its shapes and pictures, and the text
    /// of its boxes laid out by the ordinary paragraph route.
    /// </summary>
    private sealed class NativeGroupScene {
        private readonly NativeGroupTextLayout? _layOutText;
        private readonly List<Action<PdfCore.PdfPageCanvas>> _parts = new();
        private OfficeDrawing? _open;

        internal NativeGroupScene(double width, double height, NativeGroupTextLayout? layOutText) {
            (Width, Height, _layOutText) = (width, height, layOutText);
        }

        internal double Width { get; }
        internal double Height { get; }
        internal bool HasText { get; private set; }

        /// <summary>Whether the group is a diagram. Its text runs over a frame that is too small for it, where a text box clips it.</summary>
        internal bool IsDiagram { get; init; }

        /// <summary>The fonts of the document, for the text of a diagram that is drawn with its shapes.</summary>
        internal NativeFontMap? FontMap { get; init; }

        /// <summary>Whether content that cannot be drawn is left out, instead of the group taking another route.</summary>
        private bool LeavesOutUnsupported { get; init; }

        /// <summary>Whether something was left out.</summary>
        internal bool LeftOut { get; private set; }

        /// <summary>Leaves out what cannot be drawn, or returns false when the group then takes another route. A diagram has none.</summary>
        internal bool LeaveOut() => LeftOut = LeavesOutUnsupported || IsDiagram;

        /// <summary>An empty scene of the same frame that leaves out what cannot be drawn.</summary>
        internal NativeGroupScene WithoutUnsupported() => new(Width, Height, _layOutText) { IsDiagram = IsDiagram, FontMap = FontMap, LeavesOutUnsupported = true };

        /// <summary>The drawing that takes the group's next shapes. A group without text is this one drawing.</summary>
        internal OfficeDrawing Drawing {
            get {
                if (_open == null) {
                    OfficeDrawing drawing = _open = new OfficeDrawing(Width, Height);
                    _parts.Add(canvas => canvas.Drawing(drawing, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(Width), OfficeLength.Points(Height)));
                }
                return _open;
            }
        }

        /// <summary>Adds the text of a box over the shapes drawn so far, or returns false when it needs another route.</summary>
        internal bool TryAddText(WordDocument document, OfficeXmlNode shape, OfficeXmlNode content, double x, double y, double width, double height, double outline, double rotation = 0D) {
            if (_layOutText == null) return IsDiagram && AddDiagramText(document, shape.Child(WordXml.Wps, "bodyPr"), content, x, y, width, height, rotation);
            OfficeXmlNode body = shape.Child(WordXml.Wps, "bodyPr");
            if (body.Int32Attr("rot") is > 0 or < 0 || rotation != 0D && WordXml.ParseBoolean(body.Attr("upright")) == true || body.Attr("vert") is not (null or "horz" or "vert" or "vert270") || body.Int32Attr("numCol") is > 1 ||
                body.Child(WordXml.A, "normAutofit").Exists || body.Child(WordXml.A, "prstTxWarp") is { Exists: true } warp && warp.Attr("prst") != "textNoShape" ||
                content.HasDescendant(WordXml.W, "txbxContent") || content.ModelDescendants("tbl").Any() ||
                !TryGetNativeTextBoxInsets(shape.Child(WordXml.Wps, "spPr"), body, width, height, out double left, out double top, out double right, out double bottom)) return false;
            // Text that runs down or up the box is laid out upright and turned with its frame. The insets belong to the sides of the box.
            int turn = body.Attr("vert") switch { "vert" => 90, "vert270" => 270, _ => 0 };
            (double frameWidth, double frameHeight) = turn == 0 ? (width, height) : (height, width);
            (left, top, right, bottom) = turn switch { 90 => (top, right, bottom, left), 270 => (bottom, left, top, right), _ => (left, top, right, bottom) };
            double contentWidth = frameWidth - left - right - 2D * outline, contentHeight = frameHeight - top - bottom - 2D * outline;
            List<WordParagraph> paragraphs = GetNativeTextBoxParagraphs(document, content);
            if (!(contentWidth > 0D) || !(contentHeight > 0D) || !CanLayOutNativePlacedTextBoxContent(content, paragraphs, contentWidth)) return false;
            IReadOnlyList<PdfCore.IPdfBlock> blocks = _layOutText(paragraphs, contentWidth);
            double alignment = body.Attr("anchor") switch { "ctr" => .5D, "b" => 1D, _ => 0D };
            if (blocks.Count > 0) {
                void Place(PdfCore.PdfPageCanvas canvas, double frameX, double frameY) => canvas.PlacedFlow(blocks, frameX + left + outline, frameY + top + outline,
                    contentWidth, contentHeight, frameX, frameY, frameWidth, frameHeight, contentAlignment: alignment, contentRunsOver: IsDiagram);
                if (rotation == 0D && turn == 0) _parts.Add(canvas => Place(canvas, x, y));
                // The text of a turned shape is laid out upright and turned with it.
                else _parts.Add(canvas => canvas.Effect(OfficeTransform.RotateDegrees(rotation + turn, frameWidth / 2D, frameHeight / 2D)
                    .Then(OfficeTransform.Translate(x + (width - frameWidth) / 2D, y + (height - frameHeight) / 2D)), 1D,
                    target => Place(target, 0D, 0D)));
            }
            _open = null;
            return HasText = true;
        }

        // Draws the text with the shapes, where the group has no text flow. It runs over a frame that is too small, as in Office.
        private bool AddDiagramText(WordDocument document, OfficeXmlNode body, OfficeXmlNode content, double x, double y, double width, double height, double rotation) {
            double Inset(string name) => (body.Int32Attr(name) ?? 0) / 12700D;
            double left = Inset("lIns"), top = Inset("tIns"), textWidth = width - left - Inset("rIns"), textHeight = height - top - Inset("bIns");
            List<OfficeRichTextParagraph> paragraphs = CreateNativeDiagramText(GetNativeTextBoxParagraphs(document, content), FontMap);
            if (!(textWidth > 0D) || !(textHeight > 0D) || paragraphs.Count == 0) return false;
            // More height than the text can take, on the sides where it runs over.
            double room = paragraphs.Sum(paragraph => {
                double size = paragraph.Runs.Max(run => run.FontSize.ToPoints());
                double line = Math.Max(3D * size, paragraph.LineSpacing?.Height?.ToPoints() ?? 1.5D * size * (paragraph.LineSpacing?.MultipleValue ?? 1D));
                return paragraph.Margins.Top + paragraph.Margins.Bottom + line * (1D + paragraph.Runs.Sum(run => run.Text.Length) * Math.Max(1D, size / textWidth));
            });
            const double maximumRoom = 10000D;
            bool mayNotFit = room > maximumRoom;
            room = Math.Min(room, maximumRoom);
            (OfficeTextVerticalAlignment anchor, double above, double below) = body.Attr("anchor") switch {
                "ctr" => (OfficeTextVerticalAlignment.Center, room, room), "b" => (OfficeTextVerticalAlignment.Bottom, room, 0D), _ => (OfficeTextVerticalAlignment.Top, 0D, room)
            };
            bool wrap = body.Attr("wrap") != "none";
            var text = new OfficeDrawing(textWidth, above + textHeight + below);
            try {
                text.AddRichTextParagraphs(paragraphs, 0D, 0D, text.Width, text.Height, anchor, wrapText: wrap);
            } catch (ArgumentException) {
                // More text than a drawing takes.
                return false;
            }
            // The estimate is generous, so only the measured text says whether its last lines are cut.
            LeftOut |= mayNotFit && OfficeDrawingTextLayout.CreateParagraphs(paragraphs, text.Width, double.MaxValue,
                OfficeDrawingTextLayout.CreateMetrics(text).MeasureText, wrap).Height > text.Height;
            Drawing.AddEffectDrawing(text, OfficeTransform.Translate(left, top - above).Then(OfficeTransform.RotateDegrees(rotation, width / 2D, height / 2D)).Then(OfficeTransform.Translate(x, y)));
            return HasText = true;
        }

        internal void Paint(PdfCore.PdfPageCanvas canvas) {
            foreach (Action<PdfCore.PdfPageCanvas> part in _parts) part(canvas);
        }
    }

    /// <summary>The room a box keeps between its edges and its text: its insets, and the text rectangle of a rounded shape.</summary>
    private static bool TryGetNativeTextBoxInsets(OfficeXmlNode properties, OfficeXmlNode body, double width, double height,
        out double left, out double top, out double right, out double bottom) {
        double Inset(string name, int fallback) => (body.Int32Attr(name) ?? fallback) / 12700D;
        left = Inset("lIns", 91440);
        right = Inset("rIns", 91440);
        top = Inset("tIns", 45720);
        bottom = Inset("bIns", 45720);
        if (left < 0D || right < 0D || top < 0D || bottom < 0D) return false;
        // A rounded box sets its text inside the corners: DrawingML's text rectangle for the shape
        // is inset by 29.289% of the corner radius on every side.
        double textRectangleInset = GetNativePlacedTextBoxCornerRadius(properties, width, height) * 0.29289D;
        bool ellipse = properties.Child(WordXml.A, "prstGeom").Attr("prst") == "ellipse";
        double insetX = ellipse ? width * 0.146447D : textRectangleInset;
        double insetY = ellipse ? height * 0.146447D : textRectangleInset;
        left += insetX;
        right += insetX;
        top += insetY;
        bottom += insetY;
        return true;
    }

    /// <summary>Lays out the text of a group's boxes as its story lays out its own paragraphs.</summary>
    private static NativeGroupTextLayout? CreateNativeGroupTextLayout(INativePdfFlow pdf, WordSection? section,
        Func<WordParagraph, (int Level, string Marker)?>? getMarker, NativeNoteNumbering? notes, WordPdfExportOptions? options,
        NativeDocumentDefaults defaults, NativeFontMap fontMap) =>
        section == null || getMarker == null || notes == null ? null
            : (paragraphs, width) => pdf.CaptureBlocks(builder => RenderNativeTextBoxFrameContent(builder,
                pdf.PageSize, section, paragraphs, getMarker, notes, options, defaults with { ShapeGroupIsDrawn = true }, fontMap, width));
}
