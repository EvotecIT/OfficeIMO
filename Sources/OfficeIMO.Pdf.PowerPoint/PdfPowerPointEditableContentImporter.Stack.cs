using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

public static partial class PdfPowerPointConverterExtensions {
    private const double WideGapInEms = 1.5D, FractionGapInEms = 0.45D, CellGapInEms = 0.7D;

    /// <summary>A text box to write: a group of lines, or one line of its own.</summary>
    private sealed record EditableText(PdfCore.PdfLogicalTextBlock Block, TextGroup? Group, bool Partial, EditableBounds Bounds, double Order) {
        /// <summary>Whether the text is the sign of a root, which ends where the line over its content starts.</summary>
        internal bool IsRoot { get; init; }
    }

    private sealed class EditableStack {
        internal int Shapes { get; set; }
        internal int Images { get; set; }
        internal int KeptElements { get; set; }
        internal int OmittedShapes { get; set; }
        internal int OmittedImages { get; set; }
        internal bool LimitReached { get; set; }
    }

    /// <summary>
    /// Writes shapes, pictures and text the way the page stacks them. Shapes and pictures follow the order of the page.
    /// Text follows the reading order and goes on top, except for text that a later shape or picture covers: it goes
    /// right below the first of these.
    /// </summary>
    private static EditableStack WriteStack(
        PptCore.PowerPointDocument presentation,
        PptCore.PowerPointSlide slide,
        PdfCore.PdfLogicalPage page,
        IReadOnlyList<EditableGraphic> graphics,
        IReadOnlyList<EditableText> texts,
        int graphicsLimit,
        EditablePagePlacement placement,
        SlideLinks links,
        ICollection<PdfCore.PdfConversionWarning> warnings,
        CancellationToken cancellationToken) {
        var stack = new EditableStack();
        (double pageWidth, double pageHeight) = page.GetVisualPageSize();
        var below = new Dictionary<int, List<EditableText>>();
        var above = new List<EditableText>();
        foreach (EditableText text in texts) {
            int cover = FindCover(text, graphics);
            if (cover < 0) above.Add(text);
            else if (below.TryGetValue(cover, out List<EditableText>? waiting)) waiting.Add(text);
            else below.Add(cover, new List<EditableText> { text });
        }

        int keptPictures = 0;
        bool empty = true;
        for (int index = 0; index < graphics.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (below.TryGetValue(index, out List<EditableText>? covered)) {
                WriteTexts(covered);
                empty = false;
            }
            EditableGraphic graphic = graphics[index];
            if (graphic.Shape is { } shape) {
                if (empty && FillsSlide(shape, presentation, placement)) {
                    slide.BackgroundColor = shape.Shape.FillColor;
                    stack.Shapes++;
                    continue;
                }
                if (stack.Shapes + stack.Images >= graphicsLimit) OmitShapes(1, limit: true);
                else if (TryAddEditableShape(slide, shape, placement)) stack.Shapes++;
                else OmitShapes(1, limit: false);
                empty = false;
            } else if (graphic.Image is { } image) {
                if (!image.Assessment.CanImport) {
                    // Nothing on the page shows how this image looks, so it stays out. One that the page doesn't show is no loss.
                    AddEditableImagePlacementWarning(warnings, image.Image, image.Assessment);
                    if (!image.Assessment.IsSuppressed) stack.OmittedImages++;
                } else if (stack.Shapes + stack.Images >= graphicsLimit) {
                    stack.OmittedImages++;
                    stack.LimitReached = true;
                } else if (TryAddEditableImage(slide, page, image, placement)) {
                    AddEditableImagePlacementWarning(warnings, image.Image, image.Assessment);
                    stack.Images++;
                } else if (image.Fallback is { } fallback) {
                    WriteKept(fallback);
                } else {
                    AddEditableImagePlacementWarning(warnings, image.Image, new PdfCore.PdfImagePlacementImportAssessment(
                        PdfCore.PdfImagePlacementImportDisposition.OmitClippedPixels, image.Assessment.Opacity, image.Assessment.BlendMode));
                    stack.OmittedImages++;
                }
                empty = false;
            } else if (graphic.Kept is { } kept) {
                WriteKept(kept);
                empty = false;
            }
        }
        WriteTexts(above);
        if (keptPictures > 0) {
            string pageNumber = page.PageNumber.ToString(CultureInfo.InvariantCulture);
            warnings.Add(new PdfCore.PdfConversionWarning(
                "OfficeIMO.Pdf.PowerPoint",
                "pdf-vector-figure-rasterized",
                "PDF page " + pageNumber,
                "Drawn content without an editable PowerPoint form was kept as pictures of what the page shows.",
                OfficeDiagnosticSeverity.Information,
                OfficeConversionLossKind.Approximation,
                details: new Dictionary<string, string> {
                    ["pageNumber"] = pageNumber,
                    ["construct"] = "Drawn content",
                    ["Count"] = keptPictures.ToString(CultureInfo.InvariantCulture),
                    ["Disposition"] = "Simplified"
                }));
        }
        return stack;

        void WriteTexts(List<EditableText> list) {
            foreach (EditableText text in list) {
                cancellationToken.ThrowIfCancellationRequested();
                double room = FindRoom(text, texts, graphics, presentation.SlideSize.Width.ToPoints());
                if (text.Group != null) WriteTextGroup(slide, page, text, placement, links, graphics, room, cancellationToken);
                else WriteTextLine(slide, page, text, placement, links, graphics, room, cancellationToken);
            }
        }

        void WriteKept(KeptRegion region) {
            if (stack.Shapes + stack.Images >= graphicsLimit) {
                stack.LimitReached = true;
                Omit();
                return;
            }
            bool? written = WriteKeptRegion(slide, region, placement, pageWidth, pageHeight, cancellationToken);
            if (written == false) {
                Omit();
                return;
            }
            stack.KeptElements += region.Elements.Count;
            if (written == null) return;
            stack.Images++;
            keptPictures++;

            void Omit() {
                if (region.HoldsImage) stack.OmittedImages++;
                else OmitShapes(region.Elements.Count, limit: false);
            }
        }

        void OmitShapes(int count, bool limit) {
            stack.OmittedShapes += count;
            stack.LimitReached |= limit;
        }
    }

    private static int FindCover(EditableText text, IReadOnlyList<EditableGraphic> graphics) {
        for (int index = 0; index < graphics.Count; index++) {
            EditableGraphic graphic = graphics[index];
            // A rule or a small mark that touches a line does not hide it.
            if (graphic.Covers && graphic.Order > text.Order && graphic.Bounds.OverlapFractionOf(text.Bounds) > 0.1D) return index;
        }
        return -1;
    }

    // The paper or the background color of the source slide, which belongs to the slide and not to a shape on it.
    private static bool FillsSlide(OfficeDrawingShape shape, PptCore.PowerPointDocument presentation, EditablePagePlacement placement) {
        if (shape.Shape.Kind != OfficeShapeKind.Rectangle || shape.Shape.StrokeColor.HasValue || shape.Shape.FillColor is not { A: byte.MaxValue } || shape.Shape.FillOpacity < 1D) return false;
        EditableBounds bounds = placement.Map(shape.X, shape.Y, shape.Shape.Width, shape.Shape.Height);
        return bounds.Left <= ClipTolerance && bounds.Top <= ClipTolerance &&
            bounds.Left + bounds.Width >= presentation.SlideSize.Width.ToPoints() - ClipTolerance &&
            bounds.Top + bounds.Height >= presentation.SlideSize.Height.ToPoints() - ClipTolerance;
    }

    private static bool TryAddEditableShape(PptCore.PowerPointSlide slide, OfficeDrawingShape drawingShape, EditablePagePlacement placement) {
        OfficeShape source = drawingShape.Shape;
        OfficeLength left = OfficeLength.Points(placement.MapX(drawingShape.X)), top = OfficeLength.Points(placement.MapY(drawingShape.Y));
        OfficeLength width = OfficeLength.Points(Math.Max(0.01D, source.Width * placement.Scale)), height = OfficeLength.Points(Math.Max(0.01D, source.Height * placement.Scale));
        PptCore.PowerPointAutoShape target;
        switch (source.Kind) {
            case OfficeShapeKind.Rectangle:
                target = slide.AddShape(OfficePresetShapeType.Rectangle, left, top, width, height);
                break;
            case OfficeShapeKind.RoundedRectangle:
                target = slide.AddShape(OfficePresetShapeType.RoundRectangle, left, top, width, height);
                break;
            case OfficeShapeKind.Ellipse:
                target = slide.AddShape(OfficePresetShapeType.Ellipse, left, top, width, height);
                break;
            case OfficeShapeKind.Line:
                OfficePoint start = source.Points[0], end = source.Points[source.Points.Count - 1];
                target = slide.AddLine(
                    OfficeLength.Points(placement.MapX(drawingShape.X + start.X)),
                    OfficeLength.Points(placement.MapY(drawingShape.Y + start.Y)),
                    OfficeLength.Points(placement.MapX(drawingShape.X + end.X)),
                    OfficeLength.Points(placement.MapY(drawingShape.Y + end.Y)));
                break;
            default:
                try {
                    source.StrokeWidth *= placement.Scale;
                    slide.AddCustomGeometry(source, left, top, width, height);
                    return true;
                } catch (Exception exception) when (exception is ArgumentException or NotSupportedException or OverflowException) {
                    return false;
                }
        }
        ApplyEditableShapeStyle(target, source, placement.Scale);
        return true;
    }

    private static void CollectImagePlacements(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalImage image, GraphicsCollector collector, ICollection<PdfCore.PdfConversionWarning> warnings) {
        if (image.Placements.Count == 0) {
            AddEditableImagePlacementWarning(warnings, image, PdfCore.PdfImagePlacementImportPolicy.Analyze(page, image, placement: null));
            return;
        }
        bool payloadSupported = image.SourceImage.IsImageFile && !image.SourceImage.IsImageMask && ResolveImageFormat(image.SourceImage) != OfficeImageFormat.Unknown;
        foreach (PdfCore.PdfImagePlacement placement in image.Placements) {
            PdfCore.PdfImagePlacementImportAssessment assessment =
                PdfCore.PdfImagePlacementImportPolicy.Analyze(page, image, placement, PdfCore.PdfImageRotationSupport.AnyAngle);
            if (assessment.IsSuppressed) AddEditableImagePlacementWarning(warnings, image, assessment);
            // A mask or a file that a slide cannot hold still shows on the page.
            else if (!payloadSupported && assessment.CanImport) assessment = new PdfCore.PdfImagePlacementImportAssessment(
                PdfCore.PdfImagePlacementImportDisposition.OmitUnsupportedPaintEffect, assessment.Opacity, assessment.BlendMode);
            collector.AddImage(new PlacedImage(image, placement, assessment));
        }
    }

    private static bool TryAddEditableImage(PptCore.PowerPointSlide slide, PdfCore.PdfLogicalPage page, PlacedImage image, EditablePagePlacement placement) {
        PdfCore.PdfImagePlacementImportAssessment assessment = image.Assessment;
        if (!PdfCore.PdfImagePlacementImportPolicy.TryGetVisibleImagePayload(image.Image, assessment, out byte[] bytes, out _, out _, copy: false)) return false;
        (double x, double y, double width, double height) = assessment.GetVisibleBounds(image.Placement);
        PdfCore.PdfVisualBounds visual = page.TransformBoundsToVisual(x, y, x + width, y + height);
        PdfCore.PdfImagePlacementFrame frame = PdfCore.PdfImagePlacementImportPolicy.GetFrame(page, image.Placement, assessment);
        EditableBounds bounds = placement.Map(
            (visual.Left + visual.Right - frame.Width) / 2D, (visual.Top + visual.Bottom - frame.Height) / 2D, frame.Width, frame.Height);
        PptCore.PowerPointImage picture = AddPicture(slide, bytes, bounds);
        if (frame.Rotation > 0.01D) picture.Rotation = frame.Rotation;
        picture.HorizontalFlip = frame.FlipHorizontal;
        picture.VerticalFlip = frame.FlipVertical;
        if (assessment.HasNonDefaultOpacity) picture.FillOpacity = (100D - assessment.MappedTransparencyPercent) / 100D;
        return true;
    }

    private static IReadOnlyList<EditableText> PlanEditableTextBlocks(
        PdfCore.PdfLogicalPage page,
        EditablePagePlacement placement,
        TableLines tables,
        IReadOnlyList<PdfCore.PdfLogicalTextBlock> artifacts,
        IReadOnlyList<EditableGraphic> graphics,
        CancellationToken cancellationToken,
        out int omitted) {
        omitted = 0;
        var texts = new List<EditableText>();
        var rows = new HashSet<PdfCore.PdfLogicalTextBlock>(tables.Loose);
        var rules = new ColumnRules(page, placement, graphics);
        Dictionary<PdfCore.PdfLogicalTextBlock, PdfCore.PdfLogicalTextBlock> roots = FindRootContents(page, artifacts);
        Dictionary<PdfCore.PdfLogicalTextBlock, TextGroup> groups = BuildTextGroups(page, tables, rows, rules, roots, cancellationToken);
        var planned = new HashSet<TextGroup>();
        // The footer, the date and the number of a slide belong to what it shows, although a tagged PDF sets them apart.
        foreach (PdfCore.PdfLogicalTextBlock block in page.TextBlocks.Concat(artifacts)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (tables.Holds(block)) continue;
            bool partial = !CanReconstructEditableTextBlock(block, page);
            if (partial) {
                // Keep the runs that can be projected (for example the letters next to a colour emoji glyph)
                // instead of dropping the whole line; the omission is still reported.
                omitted++;
                if (!block.Spans.Any(span => !string.IsNullOrWhiteSpace(span.Text) && span.CanProjectReadableText(page))) continue;
            }
            groups.TryGetValue(block, out TextGroup? group);
            if (group != null && !planned.Add(group)) continue;
            // Labels that only share a line, such as two headings side by side, get a box each.
            if (group == null && !partial && page.RotationDegrees == 0 && page.SplitAtWideGaps(block, SurroundsOtherText(page, roots, block) ? FractionGapInEms : rows.Contains(block) || IsRowOfFigures(page, block) ? CellGapInEms : WideGapInEms) is { Count: > 1 } pieces) {
                AddPieces(pieces.SelectMany(rules.Split));
                continue;
            }
            if (group == null && !partial && rules.Split(block) is { Count: > 1 } cells) {
                AddPieces(cells);
                continue;
            }
            if (group == null && !partial && roots.TryGetValue(block, out PdfCore.PdfLogicalTextBlock? content)) {
                // The sign of a font for formulas hangs below its baseline, other fonts set it on the line of the text.
                PdfCore.PdfVisualBounds sign = page.TransformBoundsToVisual(block.XStart, content.BaselineY, block.XEnd, content.BaselineY + block.FontSize * 0.9D);
                // The box ends where the content starts, so it must not be wider than the sign.
                texts.Add(new EditableText(block, null, false, placement.Map(sign.Left, sign.Top, sign.Width, Math.Max(sign.Height, block.FontSize * 1.2D)), block.Spans.Max(static span => span.PaintOrder)) { IsRoot = true });
                continue;
            }
            PdfCore.PdfLogicalTextBlock[] lines = group?.Lines.ToArray() ?? new[] { block };
            EditableBounds bounds = MapTextLine(page, lines[0], placement);
            for (int index = 1; index < lines.Length; index++) bounds = bounds.Union(MapTextLine(page, lines[index], placement));
            if (partial && group == null && page.RotationDegrees == 0 && block.Spans.Where(span => !string.IsNullOrWhiteSpace(span.Text) && span.CanProjectReadableText(page)).Min(static span => span.X) is var start &&
                start > block.XStart && block.Spans.All(static span => span.RotationDegrees == 0D)) {
                // Words that follow text without readable letters stay where they are.
                double skipped = Math.Min(bounds.Width, page.TransformBoundsToVisual(block.XStart, block.BaselineY, start, block.BaselineY + 1D).Width * placement.Scale);
                bounds = new EditableBounds(bounds.Left + skipped, bounds.Top, bounds.Width - skipped, bounds.Height);
            }
            double order = lines.SelectMany(static line => line.Spans).Select(static span => span.PaintOrder).DefaultIfEmpty(double.MaxValue).Max();
            texts.Add(new EditableText(block, group, partial, bounds, order));
        }
        return texts;

        void AddPieces(IEnumerable<PdfCore.PdfLogicalTextBlock> pieces) {
            foreach (PdfCore.PdfLogicalTextBlock piece in pieces) {
                texts.Add(new EditableText(piece, null, false, MapTextLine(page, piece, placement), piece.Spans.Max(static span => span.PaintOrder)));
            }
        }
    }

    /// <summary>The upright lines of a page, which part the words at their sides as the columns of a table do.</summary>
    private sealed class ColumnRules {
        private readonly PdfCore.PdfLogicalPage _page;
        private readonly EditablePagePlacement _placement;
        private readonly EditableBounds[] _rules;

        internal ColumnRules(PdfCore.PdfLogicalPage page, EditablePagePlacement placement, IReadOnlyList<EditableGraphic> graphics) {
            _page = page;
            _placement = placement;
            _rules = page.RotationDegrees != 0 ? Array.Empty<EditableBounds>() : graphics
                .Where(static graphic => graphic.Shape?.Shape.Kind is OfficeShapeKind.Line or OfficeShapeKind.Rectangle && graphic.Bounds.Width <= 3D && graphic.Bounds.Height > graphic.Bounds.Width * 4D)
                .Select(static graphic => graphic.Bounds).ToArray();
        }

        internal IReadOnlyList<PdfCore.PdfLogicalTextBlock> Split(PdfCore.PdfLogicalTextBlock line) {
            if (_rules.Length == 0 || line.Spans.Count < 2) return new[] { line };
            PdfCore.PdfVisualBounds visual = _page.TransformBoundsToVisual(line.XStart, line.BaselineY, line.XEnd, line.BaselineY + line.FontSize * 0.7D);
            EditableBounds letters = _placement.Map(visual.Left, visual.Top, visual.Width, visual.Height);
            double[] crossing = _rules.Where(rule => rule.Top <= letters.Top && rule.Top + rule.Height >= letters.Top + letters.Height &&
                rule.Left > letters.Left && rule.Left < letters.Left + letters.Width).Select(static rule => rule.Left + rule.Width / 2D).ToArray();
            return crossing.Length == 0 ? new[] { line } : _page.SplitAtGaps(line, (end, span) => {
                double left = MapEdge(end), right = MapEdge(span.X);
                return crossing.Any(rule => rule >= left && rule <= right);
            });

            double MapEdge(double x) => _placement.MapX(_page.TransformBoundsToVisual(x, line.BaselineY, x + 0.01D, line.BaselineY + 1D).Left);
        }
    }

    /// <summary>Finds the root signs of a page whose baseline is the top of their content, each with the line of that content.</summary>
    private static Dictionary<PdfCore.PdfLogicalTextBlock, PdfCore.PdfLogicalTextBlock> FindRootContents(
        PdfCore.PdfLogicalPage page, IReadOnlyList<PdfCore.PdfLogicalTextBlock> artifacts) {
        var contents = new Dictionary<PdfCore.PdfLogicalTextBlock, PdfCore.PdfLogicalTextBlock>();
        if (page.RotationDegrees != 0) return contents;
        foreach (PdfCore.PdfLogicalTextBlock sign in page.TextBlocks.Concat(artifacts).Where(static block => block.Text.Trim() == "\u221A")) {
            if (page.TextBlocks.FirstOrDefault(line => !ReferenceEquals(line, sign) &&
                sign.BaselineY - line.BaselineY is var drop && drop > line.FontSize * 0.4D && drop < line.FontSize * 1.4D &&
                line.Spans.Any(span => Math.Abs(span.X - sign.XEnd) <= line.FontSize * 0.3D)) is { } content) contents[sign] = content;
        }
        return contents;
    }

    private static EditableBounds MapTextLine(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTextBlock block, EditablePagePlacement placement) {
        double fontSize = Math.Max(1D, block.FontSize);
        PdfCore.PdfVisualBounds visual = block.VisualBounds is PdfCore.PdfLogicalVisualBounds direct
            ? new PdfCore.PdfVisualBounds(direct.Left, direct.Top, direct.Right, direct.Bottom)
            : page.TransformBoundsToVisual(
                block.XStart,
                block.BaselineY - fontSize * 0.3D,
                Math.Max(block.XStart + 1D, block.XEnd),
                block.BaselineY + fontSize * 0.9D);
        return placement.Map(visual.Left, visual.Top, Math.Max(visual.Width, fontSize), Math.Max(visual.Height, fontSize * 1.2D));
    }

    private static void WriteTextLine(
        PptCore.PowerPointSlide slide,
        PdfCore.PdfLogicalPage page,
        EditableText text,
        EditablePagePlacement placement,
        SlideLinks links,
        IReadOnlyList<EditableGraphic> graphics,
        double room,
        CancellationToken cancellationToken) {
        PdfCore.PdfLogicalTextBlock block = text.Block;
        EditableBounds bounds = text.Bounds;
        double sourceRotation = block.Spans.Count > 0 ? block.Spans[0].RotationDegrees : 0D;
        // PDF text angles are counterclockwise in y-up space; page and PowerPoint rotation are clockwise.
        double visualRotation = NormalizeRotation(page.RotationDegrees - sourceRotation);
        // The matrix of a quarter turn is often rounded.
        if (Math.Abs(visualRotation - Math.Round(visualRotation / 90D) * 90D) < 0.1D) visualRotation = NormalizeRotation(Math.Round(visualRotation / 90D) * 90D);
        if (Math.Abs(visualRotation - 90D) < 0.01D || Math.Abs(visualRotation - 270D) < 0.01D) {
            bounds = bounds.SwapDimensionsAroundCenter();
        }
        // A source line remains one line when substitution changes its measured width.
        double widenedWidth = text.IsRoot ? bounds.Width : bounds.Width * 1.08D + Math.Max(1D, block.FontSize) * placement.Scale;
        // A shape turns around its centre, so the added width moves turned text unless the box starts elsewhere.
        double turn = visualRotation * Math.PI / 180D, added = (widenedWidth - bounds.Width) / 2D;
        PptCore.PowerPointTextBox textBox = slide.AddTextBox(string.Empty,
            OfficeLength.Points(bounds.Left + added * (Math.Cos(turn) - 1D)), OfficeLength.Points(bounds.Top + added * Math.Sin(turn)),
            OfficeLength.Points(widenedWidth), OfficeLength.Points(bounds.Height));
        textBox.TextMargins(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero);
        textBox.DisableTextWrapping();
        textBox.FillColor = OfficeColor.White;
        textBox.FillOpacity = 0D;
        textBox.StrokeColor = OfficeColor.White;
        textBox.StrokeOpacity = 0D;
        double typographyScale = GetEditableTypographyScale(page, placement.Scale);
        if (!text.Partial && PdfCore.PdfLogicalInlineText.Segment(new[] { block }, page.Links, keepsApart: links.DrawnLinesDiffer, getRuns: links.GetRuns) is { Count: > 0 } segments) {
            WriteSegments(textBox.Paragraphs[0], RestoreSpaces(block, segments), block.FontSize, typographyScale, links, new[] { block });
        } else ApplyEditableTextRuns(textBox, block, typographyScale, links, cancellationToken, text.Partial ? page : null);
        if (text.IsRoot) textBox.Paragraphs[0].Alignment = OfficeAlignment.Right;
        if (Math.Abs(visualRotation) > 0.01D) {
            textBox.Rotation = visualRotation;
        } else if (!text.IsRoot) {
            // Words that are left out take no room.
            PdfCore.PdfLogicalTextBlock shown = text.Partial ? page.SelectSpans(block, span => span.CanProjectReadableText(page)) : block;
            FitToRoom(textBox, page, new[] { shown }, text.Partial ? MapTextLine(page, shown, placement) : text.Bounds, room, placement, links, graphics);
        }
    }
}
