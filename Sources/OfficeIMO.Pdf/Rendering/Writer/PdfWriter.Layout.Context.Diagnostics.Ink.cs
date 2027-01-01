using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private readonly List<OfficeTextInkClip> _diagnosticCanvasClips = new();
        private readonly List<bool> _diagnosticCanvasSourceClips = new();
        // The canvas clips split by whether the source already paints through them, in stack order.
        // Paint inspection only reads these, so each inspection uses them without copying.
        private readonly List<OfficeTextInkClip> _diagnosticSourceClipStack = new();
        private readonly List<OfficeTextInkClip> _diagnosticTargetClipStack = new();
        private (double Width, double Height, OfficeTextInkClip Clip)? _diagnosticPageClip;
        private readonly Dictionary<byte[], IOfficeBoundedFontProgram> _diagnosticFonts = new();
        private bool _diagnosticPaintHidden;
        private PdfCreateOptions? _diagnosticTextOptions;
        private PdfCreateOptions? _diagnosticTextSource;

        // Never register speculative leader/omitted glyphs in the output document's subset.
        private PdfCreateOptions DiagnosticTextOptions {
            get {
                if (_diagnosticTextOptions == null || !ReferenceEquals(_diagnosticTextSource, currentOpts) || !_diagnosticTextOptions.HasSameMeasurementFonts(currentOpts)) {
                    _diagnosticTextOptions = currentOpts.CreateTextMeasurementSnapshot();
                    _diagnosticTextSource = currentOpts;
                }
                return _diagnosticTextOptions;
            }
        }

        /// <summary>Inspects final composed paint without changing text operators or line admission.</summary>
        private void ReportRichPaintDiagnostics(PaintDiagnosticCodes codes, PaintDiagnosticSource source, RichParagraphBlock block,
            List<List<RichSeg>> lines, IReadOnlyList<double> heights, double firstBaseline,
            double fontSize, double leading, double textX, double textWidth,
            TableCellContentFrame frame, bool clipsToFrame = true,
            IReadOnlyList<OfficeAlignment?>? alignments = null, IReadOnlyList<double>? offsets = null,
            IReadOnlyList<double>? widths = null, PdfStandardFont? baselineFont = null,
            OfficeTransform? localTransform = null, TableCellContentFrame? secondClip = null,
            double? firstLineX = null, double? firstLineWidth = null, List<double>? topGaps = null,
            bool hasFollowingParagraphLines = false, IReadOnlyList<BidiParagraphLine?>? bidiLevels = null) {
            if (!currentOpts.HasDiagnosticsReport || _diagnosticPaintHidden) return;
            // Match WriteRichParagraph's fragment top before expanding rows or
            // applying any later line's gap, baseline or orientation placement.
            double paragraphStartTop = firstBaseline + GetAscenderForOptions(
                baselineFont ?? ChooseNormal(currentOpts.DefaultFont), fontSize, currentOpts);
            PdfLineSpacing? paragraphLineSpacing = (block.Style ?? currentOpts.DefaultParagraphStyleSnapshot)?.LayoutLineSpacing;
            IReadOnlyList<BidiParagraphLine?> paragraphLevels = bidiLevels ?? ResolveRichParagraphBidiLevels(lines, block.ExplicitBidiLevel);
            RichPaintRows? paintRows = ExpandRichPaintRows(lines, heights, leading, textX, textWidth,
                firstLineX, firstLineWidth, offsets, widths, topGaps);
            if (paintRows != null) {
                lines = paintRows.Lines;
                heights = paintRows.Heights;
                offsets = paintRows.Offsets;
                widths = paintRows.Widths;
                topGaps = paintRows.Gaps;
                firstLineX = null;
                firstLineWidth = null;
            }
            OfficeTransform transform = (localTransform ?? OfficeTransform.Identity).Then(_canvasEffectToPage);
            if (!transform.TryInvert(out _)) return; // Singular paint has no filled area.
            List<OfficeTextInkClip> sourceClips = _diagnosticSourceClipStack;
            List<OfficeTextInkClip> targetClips = _diagnosticTargetClipStack;
            PdfCreateOptions page = physicalPageOptions ?? currentOpts;
            double pageWidth = page.PageWidth.ToPoints(), pageHeight = page.PageHeight.ToPoints();
            if (_diagnosticPageClip is not { } cachedPage || !cachedPage.Width.Equals(pageWidth) || !cachedPage.Height.Equals(pageHeight)) {
                cachedPage = (pageWidth, pageHeight, DiagnosticRectangleClip(new TableCellContentFrame(0D, pageHeight,
                    pageWidth, pageHeight), OfficeTransform.Identity));
                _diagnosticPageClip = cachedPage;
            }
            OfficeTextInkClip pageClip = _overlayPaper is { } paper ? DiagnosticRectangleClip(paper, OfficeTransform.Identity) : cachedPage.Clip;
            // The inspection state is reused across paragraphs, so its glyph callbacks are created once.
            PaintGlyphInspection inspection = _paintGlyphInspection ?? new PaintGlyphInspection(this);
            _paintGlyphInspection = null;
            inspection.Begin(transform, clipsToFrame, targetClips);
            string? unmeasuredReason = null;
            double baseline = firstBaseline;
            IReadOnlyList<BidiParagraphLine?> lineBidiLevels = MapBidiLevelsToPaintRows(paragraphLevels, paintRows);
            try {
                // Ink inspection consumes clips synchronously; keep separate scratch builders for its prefix comparisons.
                List<OfficeTextInkClip>? intrinsicClipBuilder = null;
                List<OfficeTextInkClip>? sourcePaintClipBuilder = null;
                List<OfficeTextInkClip>? admittedClipBuilder = null;
                List<OfficeTextInkClip>? frameClipBuilder = null;
                List<OfficeTextInkClip>? pageClipBuilder = null;
                OfficeTextInkClip? secondInkClipCache = null;
                // A summarized cell only needs each finding once. Whole glyphs that lie beyond a clip prove that
                // finding from their exact outline extrema, so the exact ink measurement runs only when no glyph does.
                bool summarizing = _diagnosticCellAddress != null && currentOpts.TableCellDiagnosticSummary != null;
                DiagnosticRectangleBounds sourceBounds = summarizing ? DiagnosticRectangleBounds.Of(sourceClips, this) : default;
                DiagnosticRectangleBounds admittedBounds = summarizing ? sourceBounds.Intersect(DiagnosticRectangleBounds.Of(targetClips, this)) : default;
                inspection.Summarizing = summarizing;
                inspection.SourceBounds = sourceBounds;
                inspection.AdmittedBounds = admittedBounds;
                for (int index = 0; index < lines.Count; index++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    List<RichSeg> line = lines[index];
                    BidiParagraphLine? bidiLevel = lineBidiLevels[index];
                    double lineY = AdjustRichLineBaseline(baseline - (topGaps?[index] ?? 0D), line, currentOpts, fontSize, baselineFont);
                    RunBackgroundBand backgroundBand = GetRunBackgroundBand(baseline - (topGaps?[index] ?? 0D), line, GetRichLineHeight(heights, index, leading), currentOpts, fontSize, baselineFont);
                    double available = ResolveRichLineWidth(textWidth, firstLineWidth, widths, index);
                    double origin = ResolveRichLineXOrigin(textX, firstLineX, offsets, index);
                    OfficeAlignment alignment = ResolveRichLineAlignment(ResolveParagraphAlignment(block), alignments, index);
                    List<RichSeg> paintLine = SplitInterleavedBidiSegments(line, bidiLevel, currentOpts, block.InheritsRightToLeft);
                    RichLineJustification justification = PlanRichLineJustification(paintLine, alignment,
                        block.Style ?? currentOpts.DefaultParagraphStyleSnapshot, available,
                        index == lines.Count - 1 && !hasFollowingParagraphLines, currentOpts);
                    line = justification.Segments;
                    double wordSpacing = justification.WordSpacing;
                    BidiLineLayout? bidi = bidiLevel != null ? CreateBidiLineLayout(line, bidiLevel, wordSpacing,
                        block.ExplicitBidiLevel.HasValue, DiagnosticTextOptions, block.InheritsRightToLeft) : null;
                    double advance = justification.Width + (bidi?.WidthAdjustment ?? 0D);
                    double dx = alignment == OfficeAlignment.Center || justification.AlignCenter ? Math.Max(0D, (available - advance) / 2D)
                        : alignment == OfficeAlignment.Right || justification.AlignRight ? Math.Max(0D, available - advance) : 0D;
                    double cursor = dx;
                    // Paragraph frames may differ on the first line or alongside floats.
                    TableCellContentFrame effectiveFrame = clipsToFrame ? frame
                        : new TableCellContentFrame(origin, frame.Top, available, frame.Height);
                    OfficeTextInkClip frameClip = DiagnosticRectangleClip(effectiveFrame, transform);
                    // These values have exactly the lifetime and clip bindings of ContainsGlyph below.
                    bool positiveDiagonal = transform.M12 == 0D && transform.M21 == 0D
                        && transform.M11 > 0D && transform.M22 > 0D;
                    DiagnosticGlyphClipBounds glyphClipBounds = positiveDiagonal
                        ? CreateDiagnosticGlyphClipBounds(targetClips, frameClip, pageClip, secondClip, transform)
                        : default;
                    inspection.PositiveDiagonal = positiveDiagonal;
                    inspection.GlyphClipBounds = glyphClipBounds;
                    for (int partIndex = 0; partIndex < line.Count; partIndex++) {
                        RichSeg segment = line[partIndex];
                        double gap = segment.LeadingSpace ? segment.LeadingAdvance +
                            (segment.LeadingSpaceIsExpandable ? wordSpacing * segment.LeadingSpaceCount : 0D) : 0D;
                        double gapX = origin + (bidi == null ? cursor : dx + bidi.GapX[partIndex]);
                        cursor += gap;
                        if (bidi != null) cursor = dx + bidi.VisualX[partIndex];
                        double x = origin + cursor;
                        double size = EffectiveRichFontSize(segment.FontSize, segment.Baseline);
                        double runY = lineY + TextRiseForBaseline(segment.FontSize, segment.Baseline) + segment.LineAlignmentRise;
                        double width = bidi?.Widths[partIndex] ?? GetRichSegmentWidth(segment);
                        if (segment.BackgroundColor.HasValue && (width > 0D || gap > 0D)) {
                            var background = backgroundBand.GetBox(segment, x - (bidi == null ? gap : 0D), width + (bidi == null ? gap : 0D), lineY, currentOpts);
                            Paint(DiagnosticRectangle(background.X, background.Y, background.Width, background.Height));
                            if (bidi != null && gap > 0D) {
                                var gapBox = backgroundBand.GetBox(segment, gapX, gap, lineY, currentOpts, pad: false);
                                Paint(DiagnosticRectangle(gapBox.X, gapBox.Y, gapBox.Width, gapBox.Height));
                            }
                        }
                        if (segment.LeadingSpace && segment.LeadingUnderlineStyle != OfficeTextDecorationStyle.None &&
                            segment.LeadingTabLeader == PdfTabLeaderStyle.None && segment.LeadingSpaceIsExpandable)
                            Decoration(gapX, gap, lineY + segment.LeadingDecorationTextRise - segment.LeadingDecorationFontSize * .15D,
                                segment.LeadingUnderlineStyle);
                        if (segment.LeadingTabLeader != PdfTabLeaderStyle.None) {
                            string leader = BuildTabLeaderText(gap, segment, DiagnosticTextOptions);
                            foreach (var glyph in DiagnosticGlyphContours(segment, leader, gapX, runY)) Paint(glyph.Contours, nominalGlyphBounds: glyph.NominalBounds);
                        }
                        if (segment.InlineElement is PdfInlineBox box) {
                            double bottom = lineY + box.BaselineOffset.ToPoints() + (box.UsesRunTextMetrics ? segment.LineAlignmentRise : 0D);
                            if (box.SourceRule is { } rule) {
                                if (box.Width.ToPoints() > 0D) {
                                    foreach (PdfInlineRule.InkBand band in rule.Bands)
                                        Paint(DiagnosticRectangle(x, lineY + segment.LineAlignmentRise + band.BaselineOffset, box.Width.ToPoints(), band.Height));
                                }
                            } else if (box.Background.HasValue) Paint(DiagnosticRectangle(x, bottom, box.Width.ToPoints(), box.Height.ToPoints()));
                            if (box.BorderColor.HasValue && box.BorderWidth.ToPoints() > 0D) {
                                double half = box.BorderWidth.ToPoints() / 2D;
                                var ring = DiagnosticRectangle(x - half, bottom - half, box.Width.ToPoints() + box.BorderWidth.ToPoints(), box.Height.ToPoints() + box.BorderWidth.ToPoints());
                                if (box.Width.ToPoints() > box.BorderWidth.ToPoints() && box.Height.ToPoints() > box.BorderWidth.ToPoints()) {
                                    var hole = DiagnosticRectangle(x + half, bottom + half, box.Width.ToPoints() - box.BorderWidth.ToPoints(), box.Height.ToPoints() - box.BorderWidth.ToPoints())[0];
                                    hole.Reverse(); ring.Add(hole);
                                }
                                Paint(ring);
                            }
                        } else if (segment.InlineElement is PdfInlineImage image) {
                            double imageX = image.TableTextRotation > 0 ? origin + available - cursor - image.Width.ToPoints() : x;
                            var pictureClip = GetImportedPictureClip(image, paragraphLineSpacing,
                                imageX, lineY, paragraphStartTop, currentOpts.PageWidth.ToPoints());
                            OfficeTextInkClip? intrinsicParagraphClip = pictureClip is { } clip
                                ? DiagnosticRectangleClip(new TableCellContentFrame(clip.X, clip.Bottom + clip.Height,
                                    clip.Width, clip.Height), OfficeTransform.Identity) : null;
                            foreach (var paint in DiagnosticInlineImagePaint(image, imageX,
                                GetInlineElementBaseline(image, paragraphLineSpacing, lineY, baseline - (topGaps?[index] ?? 0D) + paragraphStartTop - firstBaseline))) {
                                // This clip defines the intended source picture paint.
                                // Only additional frame, canvas or page clipping is loss.
                                List<OfficeTextInkClip> imageClips = paint.Clips;
                                if (intrinsicParagraphClip is { } sourceClip)
                                    imageClips = new List<OfficeTextInkClip>(imageClips) { sourceClip };
                                Paint(paint.Contours, imageClips);
                            }
                        } else if (segment.InlineElement == null && !segment.IsLineBoxStrut) {
                            PdfTextShowCommand? bidiCommand = bidi?.Commands?[partIndex];
                            // Text whose ink lies inside every clip has nothing to prove or paint, which settles nearly all of it.
                            bool settled = IsSegmentInkContained(segment, segment.Text, x, runY, inspection.ContainsGlyphCallback, bidiCommand);
                            if (!settled && summarizing && positiveDiagonal) ProveSegmentGlyphLoss(segment, segment.Text, x, runY, inspection.ProveGlyphLossCallback, bidiCommand);
                            if (!settled) foreach (var glyph in DiagnosticGlyphContours(segment, segment.Text, x, runY, inspection.ContainsGlyphCallback, bidiCommand)) Paint(glyph.Contours, nominalGlyphBounds: glyph.NominalBounds);
                            if (segment.Underline) {
                                if (segment.UnderlineStyle == OfficeTextDecorationStyle.Words) {
                                    PdfTextShowCommand command = bidiCommand ?? EncodeRichSegmentText(segment, currentOpts, null, null);
                                    var wordSpans = new List<(double Start, double End)>();
                                    VisitRichWordDecorationAdvances(segment, command, currentOpts, (start, end) => wordSpans.Add((start, end)));
                                    foreach (var span in wordSpans)
                                        Decoration(x + span.Start, span.End - span.Start, runY - size * .15D, OfficeTextDecorationStyle.Single);
                                }
                                else Decoration(x, width, runY - size * .15D, segment.UnderlineStyle);
                            }
                            if (segment.Strike) Decoration(x, width, runY + size * .32D, segment.StrikethroughStyle);
                        }
                        cursor += width;
                    }
                    baseline -= GetRichLineHeight(heights, index, leading);

                    void Decoration(double x, double width, double y, OfficeTextDecorationStyle style) {
                        if (width <= 0D || style == OfficeTextDecorationStyle.None) return;
                        // A straight line lies inside a rectangle known without building its stroke. When the clips
                        // hold that rectangle they hold the stroke too, which is the first thing Paint checks.
                        if (style != OfficeTextDecorationStyle.Wavy && DiagnosticPaintContained(
                            StraightDecorationBounds(x, x + width, y, style), sourceClips, targetClips,
                            frameClip, pageClip, secondClip, transform)) return;
                        // Use the writer's own stroke contours, including patterned gaps and round caps.
                        foreach (var paint in DiagnosticDecorationContours(x, x + width, y, style)) Paint(paint);
                    }
                    DiagnosticPaintBounds StraightDecorationBounds(double left, double right, double y, OfficeTextDecorationStyle style) {
                        // Encloses DiagnosticDecorationContours for every straight style: half a 0.5 pt stroke on
                        // each side, round dot caps past both ends, and both lines of a double decoration.
                        const double pad = .5D;
                        double half = style == OfficeTextDecorationStyle.Double ? Math.Max(.5D * 1.8D, .8D) / 2D + pad : pad;
                        OfficePoint a = transform.TransformPoint(new OfficePoint(left - pad, y - half));
                        OfficePoint b = transform.TransformPoint(new OfficePoint(right + pad, y - half));
                        OfficePoint c = transform.TransformPoint(new OfficePoint(left - pad, y + half));
                        OfficePoint d = transform.TransformPoint(new OfficePoint(right + pad, y + half));
                        double minX = Math.Min(Math.Min(a.X, b.X), Math.Min(c.X, d.X));
                        double maxX = Math.Max(Math.Max(a.X, b.X), Math.Max(c.X, d.X));
                        double minY = Math.Min(Math.Min(a.Y, b.Y), Math.Min(c.Y, d.Y));
                        double maxY = Math.Max(Math.Max(a.Y, b.Y), Math.Max(c.Y, d.Y));
                        return double.IsNaN(minX) || double.IsNaN(minY) || double.IsNaN(maxX) || double.IsNaN(maxY)
                            ? default : new DiagnosticPaintBounds(minX, minY, maxX, maxY);
                    }
                    void Paint(List<List<OfficePoint>> contours, List<OfficeTextInkClip>? imageClips = null, bool nominalGlyphBounds = false) {
                        foreach (var contour in contours) for (int p = 0; p < contour.Count; p++) contour[p] = transform.TransformPoint(contour[p]);
                        // Containment of actual contour points proves that no filled ink can
                        // be removed. All other cases retain the winding-aware inspection.
                        DiagnosticPaintBounds paintBounds = MeasureDiagnosticPaintBounds(contours);
                        if (imageClips == null && DiagnosticPaintContained(paintBounds, sourceClips, targetClips,
                            frameClip, pageClip, secondClip, transform)) return;
                        // Each check below can only set its flag. Once a flag is proven for this paragraph, later
                        // paint cannot change it, so only checks that can still add a finding measure ink.
                        bool checkOuter = !inspection.OuterClipped && targetClips.Count > 0 && !DiagnosticClipsContain(targetClips, paintBounds);
                        OfficeTextInkClip? secondInkClip = secondClip.HasValue
                            ? secondInkClipCache ??= DiagnosticRectangleClip(secondClip.Value, transform) : null;
                        bool checkFrame = !(clipsToFrame ? inspection.Clipped : inspection.Overflow)
                            && (!DiagnosticClipContains(frameClip, paintBounds)
                                || secondInkClip.HasValue && !DiagnosticClipContains(secondInkClip.Value, paintBounds));
                        bool checkPage = !inspection.OutsidePage && !DiagnosticClipContains(pageClip, paintBounds);
                        if (!checkOuter && !checkFrame && !checkPage) return;
                        var intrinsic = intrinsicClipBuilder ??= new List<OfficeTextInkClip>();
                        intrinsic.Clear();
                        if (imageClips != null) foreach (var imageClip in imageClips) intrinsic.Add(DiagnosticMapClip(imageClip, transform));
                        // The source already paints through these clips. Only extra target
                        // clipping can remove ink relative to that source appearance. Keep
                        // the reference clips as a prefix for additional-loss measurement.
                        var sourcePaintClips = sourcePaintClipBuilder ??= new List<OfficeTextInkClip>();
                        sourcePaintClips.Clear();
                        sourcePaintClips.AddRange(intrinsic);
                        sourcePaintClips.AddRange(sourceClips);
                        var admittedClips = admittedClipBuilder ??= new List<OfficeTextInkClip>();
                        admittedClips.Clear();
                        admittedClips.AddRange(sourcePaintClips);
                        admittedClips.AddRange(targetClips);
                        // Whether the admitted clips leave any ink. The outer-loss pass measures exactly the admitted
                        // clips, so it answers this too. A frame or page pass adds edges and cannot decide that the
                        // admitted paint is empty; it is decided on its own only when such a pass finds a loss.
                        bool? admittedInk = null;
                        if (checkOuter) {
                            var outer = OfficeRasterCanvas.MeasureNominalAdditionalInkLoss(contours, OfficeFillRule.NonZero,
                                admittedClips, sourcePaintClips.Count, cancellationToken);
                            RequireMeasured(outer.IsMeasured);
                            admittedInk = outer.HasInk;
                            inspection.OuterClipped = Loss(sourcePaintClips, admittedClips, outer.IsClipped);
                        }
                        if (admittedInk == false || !checkFrame && !checkPage) return;
                        var withFrame = frameClipBuilder ??= new List<OfficeTextInkClip>();
                        withFrame.Clear();
                        withFrame.AddRange(admittedClips);
                        withFrame.Add(frameClip);
                        if (secondInkClip.HasValue) withFrame.Add(secondInkClip.Value);
                        if (checkFrame) {
                            var frameLoss = OfficeRasterCanvas.MeasureNominalAdditionalInkLoss(contours, OfficeFillRule.NonZero,
                                withFrame, admittedClips.Count, cancellationToken);
                            if (!AdmittedInkFor(frameLoss.IsMeasured, frameLoss.IsClipped)) return;
                            if (clipsToFrame) inspection.Clipped = Loss(admittedClips, withFrame, frameLoss.IsClipped);
                            else inspection.Overflow = Loss(admittedClips, withFrame, frameLoss.IsClipped);
                        }
                        if (checkPage) {
                            var paintClips = clipsToFrame ? withFrame : admittedClips;
                            var withPage = pageClipBuilder ??= new List<OfficeTextInkClip>();
                            withPage.Clear();
                            withPage.AddRange(paintClips);
                            withPage.Add(pageClip);
                            var pageLoss = OfficeRasterCanvas.MeasureNominalAdditionalInkLoss(contours, OfficeFillRule.NonZero,
                                withPage, paintClips.Count, cancellationToken);
                            if (!AdmittedInkFor(pageLoss.IsMeasured, pageLoss.IsClipped)) return;
                            inspection.OutsidePage = Loss(paintClips, withPage, pageLoss.IsClipped);
                        }

                        // Paint the admitted clips reject entirely has nothing further to lose, so inspection stops. A
                        // measured pass without loss changes no finding whatever the admitted paint holds, so only a
                        // loss or an unmeasured pass needs the admitted paint measured on its own.
                        bool AdmittedInkFor(bool isMeasured, bool isClipped) {
                            if (!admittedInk.HasValue && (!isMeasured || isClipped)) {
                                var admitted = OfficeRasterCanvas.MeasureNominalFilledContourBounds(contours, OfficeFillRule.NonZero, admittedClips, cancellationToken);
                                RequireMeasured(admitted.IsMeasured);
                                admittedInk = admitted.HasInk;
                            }
                            if (admittedInk == false) return false;
                            RequireMeasured(isMeasured);
                            return true;
                        }

                        bool Loss(List<OfficeTextInkClip> before, List<OfficeTextInkClip> after, bool additionalLoss) {
                            if (!additionalLoss) return false;
                            if (!nominalGlyphBounds) return true;
                            var initial = OfficeRasterCanvas.MeasureNominalFilledContourBounds(contours, OfficeFillRule.NonZero, before, cancellationToken);
                            var final = OfficeRasterCanvas.MeasureNominalFilledContourBounds(contours, OfficeFillRule.NonZero, after, cancellationToken);
                            RequireMeasured(initial.IsMeasured && final.IsMeasured);
                            // Full rejection proves loss. Partial rejection proves loss from AFM
                            // extrema only when the envelope was intact and clip edges share its axes.
                            if (!initial.IsClipped && (!final.HasInk || DiagnosticAlignedRectangles(after, before.Count, transform))) return true;
                            unmeasuredReason = "Only nominal standard-font glyph bounds are available; partial path or transformed clipping requires the actual glyph outline.";
                            return false;
                        }
                    }
                }
            } catch (NotSupportedException exception) {
                unmeasuredReason = exception.Message;
            }
            var bounds = transform.TransformRectangleBounds(frame.Left, frame.Top - frame.Height, frame.Width, frame.Height);
            void Report(string diagnosticCode, string message, PdfLayoutDiagnosticKind kind, OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning) =>
                ReportAuthoredLayoutDiagnostic(diagnosticCode, source.ToString(), message, kind, bounds.Left, bounds.Bottom,
                    bounds.Right - bounds.Left, bounds.Bottom - bounds.Top, severity);
            if (unmeasuredReason != null) currentOpts.AddUnassessedLayoutWarning(codes.Unmeasured, source.ToString(), unmeasuredReason);
            if (inspection.Clipped) Report(codes.Clipped, "Paint extends outside the text clip and was clipped or omitted.", PdfLayoutDiagnosticKind.ClippedContent);
            if (inspection.OuterClipped) Report(codes.AncestorClipped, "Text or inline paint was clipped by an enclosing canvas path.", PdfLayoutDiagnosticKind.ClippedContent);
            if (inspection.OutsidePage) Report(codes.PageClipped, "Text or inline paint extends outside the physical page.", PdfLayoutDiagnosticKind.ClippedContent);
            if (inspection.Overflow && !inspection.OutsidePage) Report(codes.Overflow, "Paint extends outside the paragraph frame and was preserved.", PdfLayoutDiagnosticKind.Overflow, OfficeDiagnosticSeverity.Information);
            _paintGlyphInspection = inspection;
        }

        private static void RequireMeasured(bool measured) {
            if (!measured) throw new NotSupportedException("Authoring paint diagnostics exceeded the bounded contour inspection limit.");
        }

        private static List<List<OfficePoint>> DiagnosticRectangle(double x, double bottom, double width, double height) =>
            width <= 0D || height <= 0D ? new() : new(1) { new(4) {
                new OfficePoint(x, bottom), new OfficePoint(x + width, bottom),
                new OfficePoint(x + width, bottom + height), new OfficePoint(x, bottom + height) } };

        private static bool DiagnosticAlignedRectangles(List<OfficeTextInkClip> clips, int start, OfficeTransform toPage) {
            for (int index = start; index < clips.Count; index++) {
                if (!DiagnosticAlignedRectangle(clips[index], toPage)) return false;
            }
            return true;
        }

        /// <summary>Proves a rectangular clip uses the nominal glyph envelope's axes; corner-only rejection is otherwise unqualified.</summary>
        private static bool DiagnosticAlignedRectangle(OfficeTextInkClip clip, OfficeTransform toPage) {
            if (clip.FilledContours?.Count != 1 || !toPage.TryInvert(out OfficeTransform inverse)) return false;
            var ring = clip.FilledContours[0];
            int count = ring.Count;
            if (count == 5 && ring[0] == ring[4]) count--;
            if (count != 4) return false;
            var points = new OfficePoint[4];
            for (int index = 0; index < 4; index++) points[index] = inverse.TransformPoint(ring[index]);
            bool? previousHorizontal = null;
            for (int index = 0; index < 4; index++) {
                var start = points[index]; var end = points[(index + 1) % 4];
                bool horizontal = Math.Abs(start.Y - end.Y) <= 1E-9D;
                bool vertical = Math.Abs(start.X - end.X) <= 1E-9D;
                if (horizontal == vertical || previousHorizontal == horizontal) return false;
                previousHorizontal = horizontal;
            }
            return true;
        }

        private static OfficeTextInkClip DiagnosticMapClip(OfficeTextInkClip clip, OfficeTransform transform) {
            var mapped = new List<IReadOnlyList<OfficePoint>>();
            foreach (var ring in clip.FilledContours!) {
                var points = new List<OfficePoint>(ring.Count);
                foreach (OfficePoint point in ring) points.Add(transform.TransformPoint(point));
                mapped.Add(points);
            }
            return OfficeTextInkClip.FromFilledContours(mapped, clip.FillRule);
        }

        private static OfficeTextInkClip DiagnosticRectangleClip(TableCellContentFrame frame, OfficeTransform transform) {
            var contours = DiagnosticRectangle(frame.Left, frame.Top - frame.Height, frame.Width, frame.Height);
            foreach (var ring in contours) for (int index = 0; index < ring.Count; index++) ring[index] = transform.TransformPoint(ring[index]);
            return OfficeTextInkClip.FromFilledContours(contours, OfficeFillRule.NonZero);
        }
    }
}
