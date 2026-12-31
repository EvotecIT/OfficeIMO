using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private readonly List<TableShadow> _tableShadows = new();
        private int _tableShadowCount;

        /// <summary>The rows of one table part on one page or column, which cast one shadow together.</summary>
        private sealed class TableShadow {
            public TableShadow(OfficeShadow shadow, StringBuilder content, string token) {
                Shadow = shadow;
                Content = content;
                Token = token;
            }

            public OfficeShadow Shadow { get; }
            public StringBuilder Content { get; }
            public string Token { get; }
            public double Left { get; set; }
            public double Width { get; set; }
            public double Top { get; set; }
            public double Bottom { get; set; }
            public double CornerRadius { get; set; }
            /// <summary>Whether the table began before this part.</summary>
            public bool CutTop { get; init; }
            /// <summary>Whether the table goes on after this part.</summary>
            public bool CutBottom { get; set; }
        }

        private static bool CastsShadow(OfficeShadow? shadow) => shadow != null && shadow.Opacity > 0D && PdfThemeColors.Literal(shadow.Color).A > 0;

        /// <summary>Paints the shadow of a block's box at the current place, which must be below the block itself.</summary>
        /// <param name="shadow">The shadow, or null for none.</param>
        /// <param name="outline">The unpainted outline of the block.</param>
        /// <param name="x">Left edge of the outline.</param>
        /// <param name="bottom">Bottom edge of the outline.</param>
        /// <param name="opaque">Whether the block hides everything below it. The shadow is cut out of any other box.</param>
        /// <param name="onCanvas">Whether the block has its place in a canvas, whose items keep their order.</param>
        /// <param name="slice">The lowest and highest place the shadow may reach, or null for no limit.</param>
        /// <param name="viewport">The table cell that cuts the block and its shadow, or null.</param>
        private void DrawBlockShadow(OfficeShadow? shadow, OfficeShape outline, double x, double bottom, bool opaque, bool onCanvas = false,
            (double Low, double High)? slice = null, TableCellContentFrame? viewport = null) {
            if (!CastsShadow(shadow) || outline.Width <= 0D || outline.Height <= 0D) return;
            outline.FillColor = global::OfficeIMO.OfficeColor.Black;
            outline.StrokeColor = null;
            outline.StrokeWidth = 0D;
            outline.Shadow = shadow;
            outline = PdfThemeColors.WithLiteralEffects(outline);
            // Without transparency a soft shadow is an opaque picture whose light edge would cover the text and fills around
            // it. In the page flow it goes below them all instead.
            if (currentOpts.WritesOpaqueArtwork && !_drawingIsOpacityData && !onCanvas && _canvasEffectToPage.Equals(OfficeTransform.Identity)) {
                StringBuilder page = sb;
                sb = new StringBuilder();
                try {
                    PaintBlockShadow(shadow!, outline, x, bottom, opaque, slice, viewport);
                    behindTextCanvases.Add((long.MinValue, sb.ToString()));
                } finally {
                    sb = page;
                }
                return;
            }
            PaintBlockShadow(shadow!, outline, x, bottom, opaque, slice, viewport);
        }

        /// <summary>How far a shadow reaches past the outline that casts it, at most.</summary>
        private static double ShadowReach(OfficeShadow shadow) =>
            Math.Abs(shadow.OffsetX) + Math.Abs(shadow.OffsetY) + shadow.BlurRadius * 2D + Math.Abs(shadow.SpreadRadius) + 2D;

        /// <summary>
        /// Paints the shadow of one part of a box that a page or column break cuts. The shadow of the whole box is cut there too,
        /// so an edge that the break made casts none.
        /// </summary>
        private void DrawBoxPartShadow(OfficeShadow? shadow, double x, double bottom, double boxWidth, double boxHeight, double cornerRadius,
            bool opaque, bool cutTop, bool cutBottom) {
            if (!CastsShadow(shadow) || boxWidth <= 0D || boxHeight <= 0D) return;
            if (!cutTop && !cutBottom) {
                DrawBlockShadow(shadow, CreateBoxOutline(boxWidth, boxHeight, cornerRadius), x, bottom, opaque);
                return;
            }
            // The outline goes on past the cut far enough that its far edge leaves no trace in this part.
            double reach = ShadowReach(shadow!) + cornerRadius, above = cutTop ? reach : 0D, below = cutBottom ? reach : 0D;
            DrawBlockShadow(shadow, CreateBoxOutline(boxWidth, boxHeight + above + below, cornerRadius), x, bottom - below, opaque,
                slice: (cutBottom ? bottom : bottom - reach, bottom + boxHeight + (cutTop ? 0D : reach)));
        }

        private void PaintBlockShadow(OfficeShadow shadow, OfficeShape outline, double x, double bottom, bool opaque, (double Low, double High)? slice,
            TableCellContentFrame? viewport) {
            bool artifact = emitGeneratedStructure && !_suppressCanvasAccessibilityWrappers;
            AppendArtifactBegin(sb, artifact);
            double reach = ShadowReach(shadow);
            if (viewport is { } cell)
                new ContentStreamBuilder(sb).SaveState().Rectangle(cell.Left, cell.Top - cell.Height, cell.Width, cell.Height).ClipPath().EndPath();
            if (slice is { } part)
                new ContentStreamBuilder(sb).SaveState().Rectangle(x - reach, part.Low, outline.Width + reach * 2D, part.High - part.Low).ClipPath().EndPath();
            if (!opaque) {
                var content = new ContentStreamBuilder(sb).SaveState();
                // The outline turns around its center, while the cut-out is written in page space.
                OfficeTransform? turn = outline.Transform is { } local
                    ? new OfficeTransform(local.M11, -local.M12, -local.M21, local.M22,
                        x + local.OffsetX + local.M21 * outline.Height,
                        bottom + outline.Height - local.OffsetY - local.M22 * outline.Height)
                    : null;
                if (turn.HasValue) content.TransformMatrix(turn.Value);
                double left = turn.HasValue ? 0D : x, low = turn.HasValue ? 0D : bottom;
                content.Rectangle(left - reach, low - reach, outline.Width + reach * 2D, outline.Height + reach * 2D);
                sb.Append('\n');
                if (outline.Kind == OfficeShapeKind.Path) {
                    AppendPathCommands(content, outline.PathCommands, left, low, outline.Height);
                } else {
                    AppendCornerRoundedPath(content, left, low, outline.Width, outline.Height, outline.CornerRadius, true, true, true, true);
                    content.ClosePath();
                }
                content.ClipPath(OfficeFillRule.EvenOdd).EndPath();
                if (turn.HasValue && turn.Value.TryInvert(out OfficeTransform back)) content.TransformMatrix(back);
            }
            DrawShapeShadowAt(outline, x, bottom);
            if (!opaque) new ContentStreamBuilder(sb).RestoreState();
            if (slice.HasValue) new ContentStreamBuilder(sb).RestoreState();
            if (viewport.HasValue) new ContentStreamBuilder(sb).RestoreState();
            AppendArtifactEnd(sb, artifact);
            pageDirty = true;
        }

        private static OfficeShape CreateBoxOutline(double boxWidth, double boxHeight, double cornerRadius) => cornerRadius > 0D
            ? OfficeShape.RoundedRectangle(boxWidth, boxHeight, Math.Min(cornerRadius, Math.Min(boxWidth, boxHeight) / 2D))
            : OfficeShape.Rectangle(boxWidth, boxHeight);

        /// <summary>Writes a panel's shadow into <paramref name="target"/>, which goes below the panel's background.</summary>
        private void DrawPanelShadow(StringBuilder target, PdfPanelStyle style, double x, double bottom, double boxWidth, double boxHeight, bool cutTop, bool cutBottom) {
            if (!CastsShadow(style.Shadow)) return;
            StringBuilder page = sb;
            sb = target;
            try {
                DrawBoxPartShadow(style.Shadow, x, bottom, boxWidth, boxHeight, style.CornerRadius.ToPoints(),
                    opaque: style.Background is { } background && PdfThemeColors.Literal(background).A == 255, cutTop, cutBottom);
            } finally {
                sb = page;
            }
        }

        private void DrawImageShadow(PageImage image, OfficeShadow? shadow) => DrawImageShadow(image, shadow, onCanvas: false);

        private Action<PageImage, OfficeShadow?> ViewportImageShadowWriter(TableCellContentFrame clip) =>
            (image, shadow) => DrawImageShadow(image, shadow, onCanvas: false, clip);

        /// <summary>Writes the shadow of a picture in a line of text, which any story of the page may hold, over what the line has painted so far.</summary>
        private void DrawInlineImageShadow(StringBuilder target, LayoutResult.Page page, PageImage image, OfficeShadow shadow, bool suppressAccessibility) =>
            PaintInLine(target, page, suppressAccessibility, () => DrawImageShadow(image, shadow, onCanvas: true));

        /// <summary>Paints a canvas in a line of text, with its top left corner at the given place in page space.</summary>
        private void RenderInlineCanvas(StringBuilder target, LayoutResult.Page page, PdfCanvasBlock canvas, double left, double top, bool suppressAccessibility) =>
            PaintInLine(target, page, suppressAccessibility, () => RenderCanvasItems(new PdfCanvasItem[] {
                new PdfCanvasEffectItem(canvas.Items, OfficeTransform.Translate(left, currentOpts.PageHeight.ToPoints() - top), 1D, OfficeBlendMode.Normal)
            }));

        private void PaintInLine(StringBuilder target, LayoutResult.Page page, bool suppressAccessibility, Action paint) {
            (StringBuilder content, LayoutResult.Page? current, bool suppressed) = (sb, currentPage, _suppressCanvasAccessibilityWrappers);
            (sb, currentPage, _suppressCanvasAccessibilityWrappers) = (target, page, suppressed || suppressAccessibility);
            try {
                paint();
            } finally {
                (sb, currentPage, _suppressCanvasAccessibilityWrappers) = (content, current, suppressed);
            }
        }

        /// <summary>Paints the shadow of a placed picture around the area it shows.</summary>
        private void DrawImageShadow(PageImage image, OfficeShadow? shadow, bool onCanvas, TableCellContentFrame? viewport = null) {
            if (!CastsShadow(shadow)) return;
            (double left, double low, double right, double high) = GetShownImageArea(image);
            (double centerX, double centerY) = GetImageRotationCenter(image);
            if (image.Outline is { } line) {
                left -= line.Width; low -= line.Width; right += line.Width; high += line.Width;
            }
            bool opaque = image.SvgDrawing is { } vector ? svgForms.IsOpaque(vector, cancellationToken)
                : image.Info.Format == OfficeImageFormat.Jpeg || image.PreparedStream is { SoftMask: null };
            if (image.ShadowNeedsOpaquePicture && !opaque) return;
            OfficeShape outline;
            if (image.ClipPath is { } clip) {
                // A clip belongs to the frame and does not turn with the picture.
                if (clip.Kind == OfficeClipPathKind.Empty || clip.Width <= 0D || clip.Height <= 0D || right <= left || high <= low) return;
                double clipLow = image.ClipY + image.ClipHeight - clip.Height;
                if (clip.Kind == OfficeClipPathKind.Path && clip.Commands.Count > 0) {
                    outline = OfficeShape.Path(clip.Width, clip.Height, clip.Commands);
                    outline.FillRule = clip.FillRule;
                } else {
                    outline = CreateBoxOutline(clip.Width, clip.Height, clip.CornerRadius);
                }
                double angle = image.RotationAngle * Math.PI / 180D;
                OfficePoint Corner(double x, double y) => new(
                    centerX + (x - centerX) * Math.Cos(angle) - (y - centerY) * Math.Sin(angle) - image.ClipX,
                    clipLow + clip.Height - centerY - (x - centerX) * Math.Sin(angle) - (y - centerY) * Math.Cos(angle));
                OfficePoint[] corners = { Corner(left, high), Corner(right, high), Corner(right, low), Corner(left, low) };
                // An upright picture in a rectangle leaves a rectangle, which a negative spread can shrink.
                if (outline.Kind == OfficeShapeKind.Rectangle && Math.Abs(Math.Sin(2D * angle)) < 1E-9D) {
                    double cutLeft = Math.Max(0D, corners.Min(static corner => corner.X)), cutRight = Math.Min(clip.Width, corners.Max(static corner => corner.X));
                    double cutTop = Math.Max(0D, corners.Min(static corner => corner.Y)), cutBottom = Math.Min(clip.Height, corners.Max(static corner => corner.Y));
                    if (cutRight > cutLeft && cutBottom > cutTop)
                        DrawBlockShadow(shadow, CreateBoxOutline(cutRight - cutLeft, cutBottom - cutTop, 0D), image.ClipX + cutLeft, clipLow + clip.Height - cutBottom, opaque, onCanvas, viewport: viewport);
                    return;
                }
                if (CutOutline(outline, corners) is { } shown)
                    DrawBlockShadow(shadow, shown, image.ClipX, clipLow, opaque, onCanvas, viewport: viewport);
                return;
            }
            if (right <= left || high <= low) return;
            outline = CreateBoxOutline(right - left, high - low, 0D);
            // Picture angles count in page space, where y points up; outlines have y pointing down.
            if (image.RotationAngle != 0D)
                outline.Transform = OfficeTransform.RotateDegrees(-image.RotationAngle, centerX - left, high - centerY);
            DrawBlockShadow(shadow, outline, left, low, opaque, onCanvas, viewport: viewport);
        }

        /// <summary>Returns the part of an outline inside a picture, whose corners run clockwise, or null when nothing is left.</summary>
        private static OfficeShape? CutOutline(OfficeShape outline, params OfficePoint[] picture) {
            // Positive to the left of an edge, which is outside, in points.
            double Outside(OfficePoint point, int edge) {
                OfficePoint a = picture[edge], b = picture[(edge + 1) % picture.Length];
                return ((b.Y - a.Y) * (point.X - a.X) - (b.X - a.X) * (point.Y - a.Y)) /
                    Math.Sqrt((b.X - a.X) * (b.X - a.X) + (b.Y - a.Y) * (b.Y - a.Y));
            }
            IReadOnlyList<OfficeFlattenedPathContour> contours = OfficeStrokeGeometry.FlattenShape(outline, 4D);
            // A picture that fills the clip leaves its curves as they are.
            if (contours.All(contour => contour.Points.All(point => Enumerable.Range(0, picture.Length).All(edge => Outside(point, edge) <= .01D)))) return outline;
            var commands = new List<OfficePathCommand>();
            foreach (OfficeFlattenedPathContour contour in contours) {
                List<OfficePoint> points = contour.Points.ToList();
                for (int edge = 0; edge < picture.Length && points.Count > 0; edge++) {
                    var kept = new List<OfficePoint>(points.Count + 2);
                    for (int index = 0; index < points.Count; index++) {
                        OfficePoint from = points[index], to = points[(index + 1) % points.Count];
                        double first = Outside(from, edge), second = Outside(to, edge);
                        if (first <= 0D) kept.Add(from);
                        if (first <= 0D != second <= 0D) {
                            double part = first / (first - second);
                            kept.Add(new OfficePoint(from.X + (to.X - from.X) * part, from.Y + (to.Y - from.Y) * part));
                        }
                    }
                    points = kept;
                }
                if (points.Count < 3) continue;
                commands.Add(OfficePathCommand.MoveTo(points[0]));
                commands.AddRange(points.Skip(1).Select(OfficePathCommand.LineTo));
                commands.Add(OfficePathCommand.Close());
            }
            if (commands.Count == 0) return null;
            OfficeShape result = OfficeShape.Path(outline.Width, outline.Height, commands);
            result.FillRule = outline.FillRule;
            return result;
        }

        /// <summary>
        /// Adds a painted row to its table's shadow. The first row of a page or column marks the place below the table;
        /// the shadow is drawn there once the height of the part is known.
        /// </summary>
        private void AddTableShadowRow(OfficeShadow? shadow, double left, double tableWidth, double top, double rowHeight,
            double gap, double cornerRadius, bool startsTable, bool endsTable) {
            if (!CastsShadow(shadow) || rowHeight <= 0D) return;
            // A table that begins right below another one of the same style casts its own shadow.
            for (int index = startsTable ? -1 : _tableShadows.Count - 1; index >= 0; index--) {
                TableShadow open = _tableShadows[index];
                // Page summary rows are a table of their own that shares the style.
                if (!ReferenceEquals(open.Shadow, shadow) || !ReferenceEquals(open.Content, sb) ||
                    Math.Abs(open.Left - left) > .001D || Math.Abs(open.Width - tableWidth) > .001D || Math.Abs(open.Bottom - gap - top) > .01D) continue;
                open.Bottom = top - rowHeight;
                open.CutBottom = !endsTable;
                open.CornerRadius = Math.Max(open.CornerRadius, cornerRadius);
                return;
            }
            // A comment, so a place that is never filled still leaves valid content.
            string token = "%OfficeIMO-table-shadow-" + (++_tableShadowCount).ToString("D6", CultureInfo.InvariantCulture) + "\n";
            _tableShadows.Add(new TableShadow(shadow!, sb, token) {
                Left = left, Width = tableWidth, Top = top, Bottom = top - rowHeight, CornerRadius = cornerRadius,
                CutTop = !startsTable, CutBottom = !endsTable
            });
            sb.Append(token);
            pageDirty = true;
        }

        /// <summary>
        /// Draws the shadows of the tables painted since <paramref name="start"/>. Runs before content is stored or moved,
        /// so that no place is left open in it.
        /// </summary>
        private void CompleteTableShadows(int start = 0) {
            if (_tableShadows.Count == 0) return;
            string content = sb.ToString(start, sb.Length - start);
            for (int index = _tableShadows.Count - 1; index >= 0; index--) {
                TableShadow open = _tableShadows[index];
                if (!ReferenceEquals(open.Content, sb)) continue;
                int at = content.IndexOf(open.Token, StringComparison.Ordinal);
                if (at < 0) {
                    // Discarded content takes its shadow with it. A place before the start belongs to an outer part.
                    if (start == 0) _tableShadows.RemoveAt(index);
                    continue;
                }
                _tableShadows.RemoveAt(index);
                StringBuilder page = sb;
                var paint = new StringBuilder();
                sb = paint;
                try {
                    DrawBoxPartShadow(open.Shadow, open.Left, open.Bottom, open.Width, open.Top - open.Bottom, open.CornerRadius, opaque: false, open.CutTop, open.CutBottom);
                } finally {
                    sb = page;
                }
                // Later places come first, so the positions of the remaining ones stay as they are.
                sb.Remove(start + at, open.Token.Length).Insert(start + at, paint.ToString());
            }
        }
    }
}
