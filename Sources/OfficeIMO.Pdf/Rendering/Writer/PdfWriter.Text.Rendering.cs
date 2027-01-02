using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static int? RegisterInlineFigureStructureElement(
        LayoutResult.Page? page,
        PdfCreateOptions options,
        string? alternativeText,
        int? parentElementIndex,
        string structureType = "Figure") {
        if (page == null ||
            options.TaggedStructureMode != PdfTaggedStructureMode.CatalogMarkers ||
            string.IsNullOrWhiteSpace(alternativeText)) {
            return null;
        }

        int markedContentId = page.NextMarkedContentId++;
        page.StructElements.Add(new PageStructElement {
            MarkedContentId = markedContentId,
            StructureType = structureType,
            AlternativeText = alternativeText!,
            ParentElementIndex = parentElementIndex
        });
        return markedContentId;
    }

    // A wrapped equation is one formula to a reader: later parts on the page join the element its first part opened.
    private static void RegisterInlineEquationPart(LayoutResult.Page? page, PdfCreateOptions options, PdfInlineImage image, PageImage pageImage, int? parentElementIndex) {
        if (page != null && image.EquationSource != null) {
            int index = page.StructElements.FindLastIndex(element => ReferenceEquals(element.EquationSource, image.EquationSource) &&
                element.ParentElementIndex == parentElementIndex);
            if (index >= 0) {
                pageImage.MarkedContentId = page.NextMarkedContentId++;
                pageImage.StructElementIndex = index;
                (page.StructElements[index].AdditionalMarkedContentIds ??= new List<int>()).Add(pageImage.MarkedContentId.Value);
                return;
            }
        }
        pageImage.MarkedContentId = RegisterInlineFigureStructureElement(page, options, image.EquationSource?.Text ?? image.AltText, parentElementIndex, "Formula");
        pageImage.StructElementIndex = FindStructElementIndex(page, pageImage.MarkedContentId, "Formula");
        if (pageImage.StructElementIndex is { } created) page!.StructElements[created].EquationSource = image.EquationSource;
    }

    private static void AppendInlineElement(
        StringBuilder sb,
        PdfInlineElement inlineElement,
        double x,
        double baseline,
        PdfCreateOptions options,
        LayoutResult.Page? page,
        List<LinkAnnotation> annotations,
        LayoutResult.Page? structurePage,
        int? parentElementIndex,
        bool suppressAccessibility) {
        LayoutResult.Page? taggingPage = suppressAccessibility ? null : structurePage;
        double bottom = baseline + inlineElement.BaselineOffset.ToPoints();
        if (inlineElement is PdfInlineImage inlineImage) {
            if (page == null) {
                throw new InvalidOperationException("Inline images require an active output page.");
            }

            ImageBlock block = inlineImage.Block;
            var margin = inlineImage.FrameMargin;
            if (inlineImage.Canvas is { } canvas) {
                page.PaintInlineCanvas?.Invoke(sb, page, canvas, x + margin.Left, bottom + inlineElement.Height.ToPoints() - margin.Top, suppressAccessibility);
                return;
            }
            PageImage pageImage = CreatePageImage(
                block,
                block.Style ?? new PdfImageStyle(),
                inlineImage.TableTextRotation == 0 ? x + margin.Left : x + (inlineElement.Width.ToPoints() - inlineElement.Height.ToPoints()) / 2D,
                inlineImage.TableTextRotation == 0 ? bottom + margin.Bottom : bottom + (inlineElement.Height.ToPoints() - inlineElement.Width.ToPoints()) / 2D,
                inlineImage.TableTextRotation == 0 ? inlineElement.Width.ToPoints() - margin.Left - margin.Right : inlineElement.Height.ToPoints(),
                inlineImage.TableTextRotation == 0 ? inlineElement.Height.ToPoints() - margin.Top - margin.Bottom : inlineElement.Width.ToPoints());
            if (inlineImage.TableTextRotation != 0) {
                pageImage.RotationAngle -= inlineImage.TableTextRotation;
                pageImage.RotationCenterX = x + inlineElement.Width.ToPoints() / 2D;
                pageImage.RotationCenterY = bottom + inlineElement.Height.ToPoints() / 2D;
            }
            if (block.Style?.Shadow is { } shadow) page.PaintInlineShadow?.Invoke(sb, page, pageImage, shadow, suppressAccessibility);
            pageImage.IsInlineDecoration = string.IsNullOrWhiteSpace(inlineElement.AltText);
            pageImage.SuppressAccessibilityWrapper = suppressAccessibility;
            page.Images.Add(pageImage);
            pageImage.InlineDrawToken = AllocateInlineImageDrawToken(page);
            if (inlineImage.SearchableText is { Length: > 0 } searchable)
                pageImage.SearchableTextContent = CreateSearchableTextContent(searchable, page, options, x, baseline, inlineElement.Width.ToPoints(), inlineElement.Height.ToPoints());
            if (!string.IsNullOrWhiteSpace(inlineElement.AltText)) {
                pageImage.EquationText = inlineImage.EquationText;
                if (inlineImage.EquationText != null) RegisterInlineEquationPart(taggingPage, options, inlineImage, pageImage, parentElementIndex);
                else {
                    pageImage.MarkedContentId = RegisterInlineFigureStructureElement(taggingPage, options, inlineElement.AltText, parentElementIndex);
                    pageImage.StructElementIndex = FindStructElementIndex(taggingPage, pageImage.MarkedContentId, "Figure");
                }
            }

            AddImageLinkAnnotation(annotations, pageImage, block.LinkUri ?? inlineImage.Link.Uri, block.LinkContents ?? inlineImage.Link.Contents,
                destinationName: inlineImage.Link.DestinationName, equation: inlineImage.EquationSource);
            sb.Append(pageImage.InlineDrawToken);
            if (inlineImage.FrameContent is { } content)
                (page.InlineFrames ??= new List<InlineFrame>()).Add(new InlineFrame(content, x + margin.Left,
                    bottom + inlineElement.Height.ToPoints() - margin.Top, ResolveInlineFrameParent(taggingPage, parentElementIndex), suppressAccessibility));
            return;
        }

        if (inlineElement is PdfInlineFormWidget inlineWidget) {
            if (page == null) throw new InvalidOperationException("Inline form fields require an active output page.");
            PrepareInlineCheckBoxGlyphUsage(inlineWidget.Field, options);
            double left = x, right = x + inlineWidget.Width.ToPoints(), top = bottom + inlineWidget.Height.ToPoints();
            if (inlineWidget.SourceRun is { } source) {
                double cursor = x;
                foreach (PdfTextRun run in NormalizeFallbackRuns(new[] { source }, ChooseNormal(options.DefaultFont), options)) {
                    RichSeg segment = CreateInlineAppearanceSegment(run, options);
                    IncludeInlineFormPaintBounds(page, segment, cursor, baseline, options,
                        ref left, ref bottom, ref right, ref top);
                    cursor += GetRichSegmentWidth(segment);
                }
            }
            FormFieldAnnotation annotation = CreateInlineFormAnnotation(inlineWidget.Field, left, bottom,
                right, top, parentElementIndex);
            annotation.InlineWidgetBaseline = baseline - bottom;
            annotation.InlineWidgetTextX = x - left;
            page.FormFields.Add(annotation);
            return;
        }

        PdfInlineBox inlineBox = (PdfInlineBox)inlineElement;
        bool tagged = options.TaggedStructureMode == PdfTaggedStructureMode.CatalogMarkers;
        int? figureMarkedContentId = RegisterInlineFigureStructureElement(taggingPage, options, inlineElement.AltText, parentElementIndex);
        bool hasAlternativeText = !suppressAccessibility && !string.IsNullOrWhiteSpace(inlineElement.AltText);
        if (hasAlternativeText) {
            sb.Append("/Figure << /Alt ")
                .Append(PdfSyntaxEscaper.TextString(inlineElement.AltText!));
            if (figureMarkedContentId.HasValue) {
                sb.Append(" /MCID ")
                    .Append(figureMarkedContentId.Value.ToString(CultureInfo.InvariantCulture));
            }

            sb.Append(" >> BDC\n");
        } else if (!suppressAccessibility) {
            AppendArtifactBegin(sb, tagged);
        }

        ContentStreamBuilder boxContent = new ContentStreamBuilder(sb).SaveState();
        if (inlineBox.SourceRule is { } rule) {
            if (inlineBox.Width.ToPoints() > 0D) {
                foreach (PdfInlineRule.InkBand band in rule.Bands) {
                    if (band.Style != OfficeTextDecorationStyle.Single) {
                        AppendInlineRulePattern(boxContent, band, x, baseline, inlineBox.Width.ToPoints());
                        continue;
                    }
                    boxContent
                        .FillColor(band.Color)
                        .Rectangle(x, baseline + band.BaselineOffset, inlineBox.Width.ToPoints(), band.Height)
                        .FillPath();
                }
            }
        } else if (inlineBox.Background.HasValue) {
            boxContent
                .FillColor(inlineBox.Background.Value)
                .Rectangle(x, bottom, inlineBox.Width.ToPoints(), inlineBox.Height.ToPoints())
                .FillPath();
        }

        if (inlineBox.BorderColor.HasValue && inlineBox.BorderWidth.ToPoints() > 0D) {
            boxContent
                .StrokeColor(inlineBox.BorderColor.Value)
                .LineWidth(inlineBox.BorderWidth.ToPoints())
                .Rectangle(x, bottom, inlineBox.Width.ToPoints(), inlineBox.Height.ToPoints())
                .StrokePath();
        }

        boxContent.RestoreState();
        if (hasAlternativeText) {
            sb.Append("EMC\n");
        } else if (!suppressAccessibility) {
            AppendArtifactEnd(sb, tagged);
        }
    }

    // The paragraph writer's rare paths keep their lambdas here, so the paragraph itself captures nothing and allocates
    // no closure for every call, line or segment.
    private static bool AllUseSimpleFontText(List<RichSeg> segments, PdfCreateOptions options) {
        for (int index = 0; index < segments.Count; index++) {
            if (!UsesSimpleFontText(segments[index], options)) return false;
        }
        return true;
    }

    private static void AppendInGroup(Action<Action> group, StringBuilder sb, string paint) => group(() => sb.Append(paint));

    private static void WriteRichParagraph(StringBuilder sb, RichParagraphBlock block, System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> lines, System.Collections.Generic.List<double> lineHeights, PdfCreateOptions opts, double startY, double fontSize, double defaultLeading, System.Collections.Generic.List<LinkAnnotation> annots, double? xOverride = null, double? widthOverride = null, double? firstLineXOverride = null, double? firstLineWidthOverride = null, string? structureType = null, int? markedContentId = null, LayoutResult.Page? structurePage = null, System.Collections.Generic.IReadOnlyList<OfficeAlignment?>? lineAlignments = null, System.Collections.Generic.IReadOnlyList<double>? lineXOffsets = null, System.Collections.Generic.IReadOnlyList<double>? lineWidths = null, bool suppressActualText = false, System.Collections.Generic.IReadOnlyList<double>? lineTopGaps = null, PdfStandardFont? baselineFont = null, string? foregroundGraphicsState = null, string? decorationGraphicsState = null, bool captureInlineForms = true, bool hasFollowingParagraphLines = false, LayoutResult.Page? fontPage = null, double paragraphSpacingAfter = 0D, TableCellContentFrame? barClipFrame = null, double paragraphSpacingBefore = 0D, Action<Action>? foregroundGroup = null, bool suppressInlineAccessibility = false, System.Collections.Generic.IReadOnlyList<BidiParagraphLine?>? paragraphBidiLevels = null) {
        SetParagraphSpacing(lines, paragraphSpacingBefore, paragraphSpacingAfter);
        List<List<RichSeg>> logicalRows = lines;
        RichPaintRows? paintRows = ExpandRichPaintRows(lines, lineHeights, defaultLeading,
            xOverride ?? opts.MarginLeft.ToPoints(), widthOverride ?? opts.PageWidth.ToPoints() - opts.MarginLeft.ToPoints() - opts.MarginRight.ToPoints(),
            firstLineXOverride, firstLineWidthOverride, lineXOffsets, lineWidths, lineTopGaps);
        if (paintRows != null) {
            lines = paintRows.Lines;
            lineHeights = paintRows.Heights;
            lineXOffsets = paintRows.Offsets;
            lineWidths = paintRows.Widths;
            lineTopGaps = paintRows.Gaps;
            firstLineXOverride = null;
            firstLineWidthOverride = null;
        }
        // Canvas artifacts can suppress accessibility structure while still
        // owning page glyphs and their font resources.
        fontPage ??= structurePage;
        double widthContent = opts.PageWidth.ToPoints() - opts.MarginLeft.ToPoints() - opts.MarginRight.ToPoints();
        double widthUsed = widthOverride ?? widthContent;
        List<TextRule>? textRules = null;
        global::OfficeIMO.OfficeColor defaultRuleColor = block.DefaultColor ?? opts.DefaultTextColor ?? global::OfficeIMO.OfficeColor.Black;
        System.Collections.Generic.List<(double X, double Y, double Width, double Height, global::OfficeIMO.OfficeColor Color)>? backgrounds = null;

        List<RunBorderBox>? runBorders = null;
        StringBuilder? runShadows = null;

        // Static, with the list passed by reference, so the paragraph allocates no closure for it.
        static void AddBackground(ref System.Collections.Generic.List<(double X, double Y, double Width, double Height, global::OfficeIMO.OfficeColor Color)>? backgrounds,
            double x, double y, double width, double height, global::OfficeIMO.OfficeColor color) {
            if (width <= 0.001D || height <= 0.001D) {
                return;
            }

            backgrounds ??= new System.Collections.Generic.List<(double X, double Y, double Width, double Height, global::OfficeIMO.OfficeColor Color)>();
            if (backgrounds.Count > 0) {
                var previous = backgrounds[backgrounds.Count - 1];
                if (previous.Color.Equals(color) &&
                    Math.Abs(previous.Y - y) <= 0.001D &&
                    Math.Abs(previous.Height - height) <= 0.001D &&
                    x <= previous.X + previous.Width + 0.25D) {
                    double left = Math.Min(previous.X, x);
                    double right = Math.Max(previous.X + previous.Width, x + width);
                    backgrounds[backgrounds.Count - 1] = (left, previous.Y, right - left, previous.Height, previous.Color);
                    return;
                }
            }

            backgrounds.Add((x, y, width, height, color));
        }

        double backgroundYOffset = 0D;
        double xOrigin = xOverride ?? opts.MarginLeft.ToPoints();
        double columnLeft = barClipFrame.HasValue ? xOrigin : opts.MarginLeft.ToPoints();
        // A page or column fragment keeps the direction its whole paragraph resolved to.
        System.Collections.Generic.IReadOnlyList<BidiParagraphLine?> bidiParagraphLevels =
            MapBidiLevelsToPaintRows(paragraphBidiLevels ?? ResolveRichParagraphBidiLevels(logicalRows, block.ExplicitBidiLevel), paintRows);
        var justification = new RichLineJustification[lines.Count];
        BidiLineLayout?[]? bidiLayouts = null;
        string?[]? reorderedLineActualText = null;
        for (int index = 0; index < lines.Count; index++) {
            List<RichSeg> paintLine = SplitInterleavedBidiSegments(lines[index], bidiParagraphLevels[index], opts, block.InheritsRightToLeft);
            if (!ReferenceEquals(paintLine, lines[index])) {
                reorderedLineActualText ??= new string[lines.Count];
                reorderedLineActualText[index] = GetReorderedLineActualText(lines[index]);
            }
            justification[index] = PlanRichLineJustification(paintLine, ResolveRichLineAlignment(ResolveParagraphAlignment(block), lineAlignments, index),
                block.Style ?? opts.DefaultParagraphStyleSnapshot,
                ResolveRichLineWidth(widthUsed, firstLineWidthOverride, lineWidths, index),
                index == lines.Count - 1 && !hasFollowingParagraphLines, opts);
            if (bidiParagraphLevels[index] is { } level) {
                bidiLayouts ??= new BidiLineLayout?[lines.Count];
                RichLineJustification plan = justification[index];
                bidiLayouts[index] = CreateBidiLineLayout(plan.Segments, level, plan.WordSpacing, block.ExplicitBidiLevel.HasValue, opts, block.InheritsRightToLeft);
            }
        }
        for (int li = 0; li < lines.Count; li++) {
            var segs = justification[li].Segments;
            bool hasLineBackground = false;
            for (int si = 0; si < segs.Count; si++) {
                if ((segs[si].BackgroundColor.HasValue || segs[si].Effects is { HasBorder: true }) && (!captureInlineForms || segs[si].FormField == null)) {
                    hasLineBackground = true;
                    break;
                }
            }

            if (!hasLineBackground) {
                backgroundYOffset += li < lineHeights.Count ? lineHeights[li] : defaultLeading;
                continue;
            }

            double authoredBaseline = startY - backgroundYOffset - (lineTopGaps != null ? lineTopGaps[li] : 0D);
            double lineY = AdjustRichLineBaseline(authoredBaseline, lines[li], opts, fontSize, baselineFont);
            RunBackgroundBand band = GetRunBackgroundBand(authoredBaseline, lines[li], li < lineHeights.Count ? lineHeights[li] : defaultLeading, opts, fontSize, baselineFont);
            double lineWidthUsed = ResolveRichLineWidth(widthUsed, firstLineWidthOverride, lineWidths, li);
            double lineXOrigin = ResolveRichLineXOrigin(xOrigin, firstLineXOverride, lineXOffsets, li);
            OfficeAlignment lineAlign = ResolveRichLineAlignment(ResolveParagraphAlignment(block), lineAlignments, li);
            double wordSpacing = justification[li].WordSpacing;
            BidiLineLayout? backgroundBidi = bidiLayouts?[li];
            double lineWForAlign = justification[li].Width + (backgroundBidi?.WidthAdjustment ?? 0D);
            double dx = AlignRichLine(columnLeft, lineXOrigin, lineWidthUsed, lineWForAlign, lineAlign, justification[li], opts);

            double xCursor = dx;
            for (int si = 0; si < segs.Count; si++) {
                var s = segs[si];
                double leadingAdvance = 0D;
                if (s.LeadingSpace) {
                    double baseGap = s.LeadingAdvance;
                    leadingAdvance = baseGap + (s.LeadingSpaceIsExpandable ? wordSpacing * s.LeadingSpaceCount : 0);
                    xCursor += leadingAdvance;
                }

                double wSeg = backgroundBidi?.Widths[si] ?? GetRichSegmentWidth(s);
                if (backgroundBidi != null) {
                    // Word and gap occupy separate visual positions; highlight each.
                    if (s.BackgroundColor.HasValue && (!captureInlineForms || s.FormField == null) && leadingAdvance > 0D) {
                        var gapBox = band.GetBox(s, lineXOrigin + dx + backgroundBidi.GapX[si], leadingAdvance, lineY, opts, pad: false);
                        AddBackground(ref backgrounds, gapBox.X, gapBox.Y, gapBox.Width, gapBox.Height, s.BackgroundColor.Value);
                    }
                    if (s.Effects is { HasBorder: true } gapEffects && leadingAdvance > 0D && FramesLeadingGap(segs, si)) {
                        var gapBox = band.GetBox(s, lineXOrigin + dx + backgroundBidi.GapX[si], leadingAdvance, lineY, opts, pad: false);
                        AddRunBorder(ref runBorders, li, gapBox.X, gapBox.Y, gapBox.Width, gapBox.Height, gapEffects);
                    }
                    xCursor = dx + backgroundBidi.VisualX[si];
                    leadingAdvance = 0D;
                }
                if (s.BackgroundColor.HasValue && (!captureInlineForms || s.FormField == null) && (wSeg > 0 || leadingAdvance > 0)) {
                    var box = band.GetBox(s, lineXOrigin + xCursor - leadingAdvance, wSeg + leadingAdvance, lineY, opts);
                    AddBackground(ref backgrounds, box.X, box.Y, box.Width, box.Height, s.BackgroundColor.Value);
                }
                if (s.Effects is { HasBorder: true } effects && (wSeg > 0D || leadingAdvance > 0D)) {
                    double gap = FramesLeadingGap(segs, si) ? leadingAdvance : 0D;
                    var box = band.GetBox(s, lineXOrigin + xCursor - gap, wSeg + gap, lineY, opts, pad: false);
                    AddRunBorder(ref runBorders, li, box.X, box.Y, box.Width, box.Height, effects);
                }

                xCursor += wSeg;
            }

            backgroundYOffset += li < lineHeights.Count ? lineHeights[li] : defaultLeading;
        }

        if (backgrounds != null || runBorders != null) {
            AppendArtifactBegin(sb, markedContentId.HasValue);
            foreach (var bg in backgrounds ?? Enumerable.Empty<(double X, double Y, double Width, double Height, global::OfficeIMO.OfficeColor Color)>()) {
                var (x, y, width, height, color) = bg;
                new ContentStreamBuilder(sb)
                    .SaveState()
                    .FillColor(color)
                    .Rectangle(x, y, width, height)
                    .FillPath()
                    .RestoreState();
            }
            if (runBorders != null) DrawRunBorders(sb, runBorders, opts);

            AppendArtifactEnd(sb, markedContentId.HasValue);
        }

        int foregroundStart = sb.Length;
        // Drawing foreground alpha belongs to glyph paint, independently of run
        // backgrounds and the decoration paint emitted after the text object.
        if (foregroundGraphicsState != null) {
            new ContentStreamBuilder(sb).SaveState().GraphicsState(foregroundGraphicsState);
        }
        // The logical replacement encloses all paragraph/link marked-content
        // transitions, so a hyperlink cannot close the identifier span early.
        bool optionalBreakText = TryBeginOptionalBreakText(sb, block, logicalRows, suppressActualText, opts, xOrigin, startY, widthUsed, fontSize);
        if (optionalBreakText) suppressActualText = true;
        AppendMarkedContentBegin(sb, structureType, markedContentId);
        bool textMarkedContentOpen = markedContentId.HasValue;
        int? textStructElementIndex = FindStructElementIndex(structurePage, markedContentId, structureType);
        PageStructElement? anchorStructure = textStructElementIndex is { } anchored ? structurePage!.StructElements[anchored] : null;
        ContentStreamBuilder content = new ContentStreamBuilder(sb)
            .BeginText()
            .GridOrigin(columnLeft)
            .TextLeading(defaultLeading);

        double yOffset = 0D;
        double baselineAscent = GetAscenderForOptions(baselineFont ?? ChooseNormal(opts.DefaultFont), fontSize, opts);
        StringBuilder? uprightCellImages = null;
        for (int li = 0; li < lines.Count; li++) {
            double lineBaseline = startY - yOffset - (lineTopGaps != null ? lineTopGaps[li] : 0D);
            double lineY = AdjustRichLineBaseline(lineBaseline, lines[li], opts, fontSize, baselineFont);
            double lineWidthUsed = ResolveRichLineWidth(widthUsed, firstLineWidthOverride, lineWidths, li);
            double lineXOrigin = ResolveRichLineXOrigin(xOrigin, firstLineXOverride, lineXOffsets, li);
            var segs = justification[li].Segments;
            OfficeAlignment lineAlign = ResolveRichLineAlignment(ResolveParagraphAlignment(block), lineAlignments, li);
            double wordSpacing = justification[li].WordSpacing;
            // Tw applies only to single-byte code 32. Composite-font lines are positioned explicitly.
            double pdfWordSpacing = wordSpacing != 0D && !AllUseSimpleFontText(segs, opts) ? 0D : wordSpacing;
            (double Top, double Bottom) lineInterval = GetRichLineInterval(lines, lineHeights, li,
                startY - yOffset + baselineAscent, lineTopGaps?[li] ?? 0D, defaultLeading, paragraphSpacingBefore, paragraphSpacingAfter);
            BidiLineLayout? bidi = bidiLayouts?[li];
            double lineWForAlign = justification[li].Width + (bidi?.WidthAdjustment ?? 0D);
            double dx = AlignRichLine(columnLeft, lineXOrigin, lineWidthUsed, lineWForAlign, lineAlign, justification[li], opts);
            content
                .TextMatrix(lineXOrigin + dx, lineY)
                .WordSpacing(pdfWordSpacing);

            double xCursor = dx;
            double currentTextRise = 0;
            bool hasRightToLeftLetters = bidi != null && HasRightToLeftLetters(segs);
            string? lineActualText = suppressActualText ? null : reorderedLineActualText?[li];
            // Readers order right-to-left letters themselves, and would turn those of a replacement text around once more.
            // Only a line that reads otherwise, such as a number before a left-to-right word, needs one.
            if (!suppressActualText && hasRightToLeftLetters) {
                lineActualText ??= GetReorderedLineActualText(segs);
                if (lineActualText != null &&
                    PdfTextDirectionAnalysis.ReadsAsPainted(segs.Select((segment, index) => (bidi!.VisualX[index], segment.Text)), lineActualText)) lineActualText = null;
            }
            // Tagged content closes and reopens the paragraph's marked content around links, inline elements and tab
            // leaders, and the line span must not interleave with it; those lines keep each run's ActualText instead.
            if (lineActualText != null && markedContentId.HasValue &&
                (!textMarkedContentOpen || segs.Any(static seg => !string.IsNullOrEmpty(seg.Uri) || !string.IsNullOrEmpty(seg.DestinationName) ||
                    seg.InlineElement != null || (seg.LeadingSpace && seg.LeadingTabLeader != PdfTabLeaderStyle.None)))) {
                lineActualText = null;
            }
            bool suppressRunActualText = suppressActualText || lineActualText != null;
            if (lineActualText != null) {
                content.BreakTextRun();
                sb.Append("/Span << /ActualText ").Append(PdfSyntaxEscaper.TextString(lineActualText)).Append(" >> BDC\n");
            }
            // Marked content stays in logical order for assistive readers.
            PdfTextShowCommand[]? visualRtl = bidi != null && !suppressRunActualText && !markedContentId.HasValue &&
                opts.TaggedStructureMode != PdfTaggedStructureMode.CatalogMarkers
                ? GetVisualRtlCommands(segs, bidi, opts) : null;
            for (int paintIndex = 0; paintIndex < segs.Count; paintIndex++) {
                int si = visualRtl == null ? paintIndex : segs.Count - 1 - paintIndex;
                var s = segs[si];
                // Line-box struts size the line but paint nothing, so they select no font.
                if (s.IsLineBoxStrut && s.Text.Length == 0 && s.LeadingAdvance == 0D) {
                    if (s.LayoutAnchor != null) {
                        var (above, below) = GetRichLineBand(lines[li], s, EffectiveRichFontSize(s.FontSize, s.Baseline), opts);
                        AddLayoutAnchorRectangle(annots, s.LayoutAnchor, lineXOrigin + xCursor, lineY - below, lineXOrigin + xCursor, lineY + above, lineInterval, anchorStructure);
                    }
                    continue;
                }
                string fontRes = GetFontResourceName(s.Font, s.NamedFont, ChooseNormal(opts.DefaultFont));
                double runFontSize = EffectiveRichFontSize(s.FontSize, s.Baseline);
                double textRise = TextRiseForBaseline(s.FontSize, s.Baseline) + s.LineAlignmentRise;
                bool syntheticOblique = opts.NeedsSyntheticOblique(s.Font, s.NamedFont);
                bool syntheticBold = opts.NeedsSyntheticBold(s.Font, s.NamedFont);
                bool inlineSeparator = s.InlineElement != null && s.InlineElement is not PdfInlineFormWidget && s.LeadingSpace;
                string? inlineLeader = inlineSeparator && s.LeadingTabLeader != PdfTabLeaderStyle.None
                    ? BuildTabLeaderText(s.LeadingAdvance + (s.LeadingSpaceIsExpandable ? wordSpacing * s.LeadingSpaceCount : 0D), s, opts)
                    : null;
                bool paintsPageText = s.InlineElement == null || inlineSeparator &&
                    (s.LeadingTabLeader == PdfTabLeaderStyle.None || inlineLeader!.Length > 0);
                if (paintsPageText) {
                    // Inline geometry needs font metrics, but only a real page
                    // glyph needs a Tf resource. Its separator may own that glyph.
                    if (s.InlineElement != null && fontPage != null)
                        MarkPageRichTextFont(fontPage, opts, s.Font, s.NamedFont);
                    content.Font(fontRes, runFontSize, syntheticOblique, syntheticBold: syntheticBold);
                    if (Math.Abs(textRise - currentTextRise) > 0.0001) {
                        content.TextRise(textRise);
                        currentTextRise = textRise;
                    }
                }

                var color = s.Color ?? block.DefaultColor ?? opts.DefaultTextColor;
                content.FillColor(color ?? global::OfficeIMO.OfficeColor.Black);
                bool hasLinkTarget = !string.IsNullOrEmpty(s.Uri) || !string.IsNullOrEmpty(s.DestinationName);
                // A tab leader only draws the eye to the next column, so tagged output marks it as a
                // layout artifact and resumes the paragraph's content after it.
                bool artifactLeader = s.LeadingSpace && s.LeadingTabLeader != PdfTabLeaderStyle.None &&
                    s.InlineElement == null && markedContentId.HasValue && structurePage != null;
                if (paintsPageText && (!hasLinkTarget || s.LeadingSpace) && !artifactLeader) {
                    EnsureTextMarkedContentOpen(
                        sb,
                        content,
                        ref textMarkedContentOpen,
                        structurePage,
                        textStructElementIndex,
                        structureType,
                        defaultLeading,
                        lineXOrigin + xCursor,
                        lineY,
                        pdfWordSpacing,
                        fontRes,
                        syntheticOblique,
                        syntheticBold,
                        runFontSize,
                        textRise,
                        color ?? global::OfficeIMO.OfficeColor.Black,
                        hasLinkTarget && s.LeadingSpace && s.LeadingTabLeader == PdfTabLeaderStyle.None && s.InlineElement == null);
                }

                double leadingGapAdvance = 0D;
                double leadingGapStartX = xCursor;
                if (s.LeadingSpace && visualRtl == null) {
                    double baseGap = s.LeadingAdvance;
                    double gap = baseGap + (s.LeadingSpaceIsExpandable ? wordSpacing * s.LeadingSpaceCount : 0);
                    leadingGapAdvance = gap;
                    if (bidi != null) {
                        xCursor = dx + bidi.GapX[si];
                        content.TextMatrix(lineXOrigin + xCursor, lineY);
                    }
                    leadingGapStartX = xCursor;
                    // A field's appearance draws the rule between its own words, so filling the field replaces it.
                    bool insideInlineField = captureInlineForms && s.FormField != null && si > 0 && ReferenceEquals(segs[si - 1].FormField, s.FormField);
                    if (!insideInlineField) AddLeadingTextRules(ref textRules, s, opts, lineXOrigin + xCursor, gap, lineY, defaultRuleColor, baselineFont ?? ChooseNormal(opts.DefaultFont));

                    if (s.InlineElement is PdfInlineFormWidget) {
                        // A control's measured separator has no ink. Icon-only
                        // fonts need not contain a SPACE glyph to advance it.
                        xCursor += gap;
                        content.BreakTextRun().TextMatrix(lineXOrigin + xCursor, lineY);
                    } else if (s.LeadingTabLeader != PdfTabLeaderStyle.None) {
                        string leader = BuildTabLeaderText(gap, s, opts, lineXOrigin + xCursor, out double leaderOffset);
                        // Tab stops stay explicit text positions so readers keep the columns.
                        content.BreakTextRun();
                        if (leader.Length > 0) {
                            if (artifactLeader) {
                                content.EndText();
                                if (textMarkedContentOpen) {
                                    AppendMarkedContentEnd(sb, markedContentId);
                                    textMarkedContentOpen = false;
                                }

                                AppendArtifactBegin(sb, enabled: true);
                                BeginRichTextObject(content, defaultLeading, pdfWordSpacing, fontRes, runFontSize,
                                    syntheticOblique, syntheticBold, color, textRise);
                            }

                            ApplyRichTextSpacing(content, s.HorizontalTextScaling, s.CharacterSpacing, pdfWordSpacing);
                            content
                                .TextMatrix(lineXOrigin + xCursor + leaderOffset, lineY)
                            .ShowText(EncodeTextShowCommand(leader, s.Font, s.NamedFont, opts, TabLeaderFeatures(s, opts), s.TextDirection, s.FontMetricScale), runFontSize, textRise, suppressRunActualText);
                            ResetRichTextSpacing(content, s.HorizontalTextScaling, s.CharacterSpacing, pdfWordSpacing);
                            if (artifactLeader) {
                                content.EndText();
                                AppendArtifactEnd(sb, enabled: true);
                                BeginRichTextObject(content, defaultLeading, pdfWordSpacing, fontRes, runFontSize,
                                    syntheticOblique, syntheticBold, color, textRise);
                                currentTextRise = textRise;
                            }
                        }
                        xCursor += gap;
                        content.BreakTextRun().TextMatrix(lineXOrigin + xCursor, lineY);
                    } else if (s.LeadingIsTab) {
                        // Built-in PDF fonts have an inkless space. Use its advance
                        // for the tab, with an independent replacement so that both
                        // adjacent words retain their exact glyph mappings. Other
                        // fonts can draw visible ink for SPACE and keep geometry only.
                        if (block.PreserveTabStops && !suppressRunActualText && gap > 0D && bidi == null && !hasLinkTarget
                            && s.NamedFont == null && s.FormField == null && UsesSimpleFontText(s, opts)) {
                            double space = MeasureRichText(" ", s.Font, null, s.FontSize, s.Baseline, opts, s.FeatureSettings);
                            if (space > 0D) {
                                var tab = EncodeTextShowCommand(" ", s.Font, null, opts, s.FeatureSettings).WithSourceText("\t");
                                // The separator has no one-to-one mapping between
                                // text and glyphs. A rectangle touching the gap
                                // must never remove either neighboring word.
                                content.EndText();
                                BeginRichTextObject(content, defaultLeading, 0D, fontRes, runFontSize,
                                    syntheticOblique, syntheticBold, color, textRise);
                                content.TextMatrix(lineXOrigin + xCursor, lineY)
                                    .HorizontalTextScaling(100D * gap / space)
                                    .ShowText(tab, runFontSize, textRise)
                                    .HorizontalTextScaling(100D).EndText();
                                BeginRichTextObject(content, defaultLeading, pdfWordSpacing, fontRes, runFontSize,
                                    syntheticOblique, syntheticBold, color, textRise);
                            }
                        }
                        xCursor += gap;
                        content.BreakTextRun().TextMatrix(lineXOrigin + xCursor, lineY);
                    } else if (!s.LeadingSpaceIsExpandable) {
                        content
                            .TextMatrix(lineXOrigin + xCursor, lineY)
                            .ShowText(EncodeTextShowCommand(" ", s.Font, s.NamedFont, opts, s.FeatureSettings, fontMetricScale: s.FontMetricScale), runFontSize, textRise, suppressRunActualText);
                        xCursor += gap;
                        content.TextMatrix(lineXOrigin + xCursor, lineY);
                    } else {
                        content.ShowText(EncodeTextShowCommand(" ", s.Font, s.NamedFont, opts, s.FeatureSettings, fontMetricScale: s.FontMetricScale), runFontSize, textRise, suppressRunActualText);
                        xCursor += gap;
                        // A separator can inherit metrics from the previous run. Its
                        // measured advance also handles CID spaces to which Tw does not apply.
                        double paintedGap = MeasureRichText(" ", s.Font, s.NamedFont, s.FontSize, s.Baseline, opts, s.FeatureSettings);
                        if (Math.Abs(wordSpacing) > 0.0001 || Math.Abs(gap - paintedGap) > 0.0001)
                            content.TextMatrix(lineXOrigin + xCursor, lineY);
                    }
                }
                if (artifactLeader && paintsPageText && !hasLinkTarget) {
                    EnsureTextMarkedContentOpen(sb, content, ref textMarkedContentOpen, structurePage, textStructElementIndex,
                        structureType, defaultLeading, lineXOrigin + xCursor, lineY, pdfWordSpacing, fontRes, syntheticOblique,
                        syntheticBold, runFontSize, textRise, color ?? global::OfficeIMO.OfficeColor.Black, isLinkLeadingWhitespace: false);
                }
                if (s.InlineElement != null) {
                    // The rise is graphics state, which outlasts the text object.
                    if (Math.Abs(currentTextRise) > 0.0001) content.TextRise(0D);
                    content.EndText();
                    if (textMarkedContentOpen) {
                        AppendMarkedContentEnd(sb, markedContentId);
                        textMarkedContentOpen = false;
                    }

                    if (structurePage != null) PromoteTextStructureContainer(structurePage, textStructElementIndex);
                    // Upright pictures keep the paragraph's top-to-bottom advance even
                    // when counterclockwise cell text advances from bottom to top.
                    double inlineX = s.InlineElement is PdfInlineImage { TableTextRotation: > 0 }
                        ? lineXOrigin + lineWidthUsed - xCursor - s.InlineElement.Width.ToPoints()
                        : lineXOrigin + xCursor;
                    if (s.Strike && s.InlineElement is PdfInlineImage { StrikePlacement: var strikeBehind } && (strikeBehind & PdfInlineImageStrike.Behind) != 0) {
                        List<TextRule>? hidden = null;
                        AddPictureStrike(ref hidden, s, inlineX, lineY, runFontSize, opts, s.DecorationColor ?? s.Color ?? block.DefaultColor ?? opts.DefaultTextColor ?? global::OfficeIMO.OfficeColor.Black);
                        if (hidden != null) AppendTextRules(sb, hidden, markedContentId.HasValue, opts);
                    }
                    PdfLineSpacing? exactSpacing = (block.Style ?? opts.DefaultParagraphStyleSnapshot)?.LayoutLineSpacing;
                    double lineAscent = GetAscenderForOptions(baselineFont ?? ChooseNormal(opts.DefaultFont), fontSize, opts);
                    bool pictureClip = BeginImportedPictureClip(sb, s.InlineElement, exactSpacing, inlineX, lineY,
                        startY + lineAscent, opts.PageWidth.ToPoints());
                    AppendInlineElement(
                        s.InlineElement is PdfInlineImage { TableTextRotation: not 0 }
                            ? uprightCellImages ??= new StringBuilder()
                            : sb,
                        s.InlineElement,
                        inlineX,
                        s.InlineElement is PdfInlineFormWidget or PdfInlineBox { UsesRunTextMetrics: true }
                            ? lineY + s.LineAlignmentRise : GetInlineElementBaseline(s.InlineElement, exactSpacing, lineY, lineBaseline + lineAscent),
                        opts,
                        fontPage,
                        annots,
                        structurePage,
                        textStructElementIndex,
                        suppressInlineAccessibility);
                    if (pictureClip) new ContentStreamBuilder(sb).RestoreState();
                    if (s.InlineElement is PdfInlineImage picture) {
                        // A picture takes its run's underline where text has it.
                        double pictureEnd = inlineX + s.InlineElement.Width.ToPoints();
                        var decoration = (s.DecorationColor ?? s.Color ?? block.DefaultColor ?? opts.DefaultTextColor) ?? global::OfficeIMO.OfficeColor.Black;
                        if (s.Underline && s.UnderlineStyle != OfficeIMO.OfficeTextDecorationStyle.Words)
                            AddMeasuredTextRule(ref textRules, inlineX, pictureEnd, lineY, s.Font, s.NamedFont, runFontSize, underline: true, opts, decoration, s.UnderlineStyle);
                        if (s.Strike) {
                            if ((picture.StrikePlacement & PdfInlineImageStrike.Behind) == 0)
                                AddPictureStrike(ref textRules, s, inlineX, lineY, runFontSize, opts, decoration);
                            if ((picture.StrikePlacement & PdfInlineImageStrike.Bar) != 0)
                                AddTextRule(ref textRules, new TextRule(inlineX, pictureEnd, lineY + GetPictureMiddle(picture), CrossedOutPictureBar, decoration, OfficeIMO.OfficeTextDecorationStyle.Single));
                        }
                        if (s.LayoutAnchor != null)
                            AddLayoutAnchorRectangle(annots, s.LayoutAnchor, inlineX, lineY - GetDescenderForOptions(s.Font, s.NamedFont, runFontSize, opts),
                                pictureEnd, lineY + s.InlineElement.BaselineOffset.ToPoints() + s.InlineElement.Height.ToPoints(), lineInterval, anchorStructure);
                    }
                    if (s.InlineElement is PdfInlineBox && (s.Underline || s.Strike)) {
                        // The gap between a list label and its text is ruled where the label is.
                        AddSegmentTextRules(ref textRules, s, command: null, opts, inlineX, s.InlineElement.Width.ToPoints(), lineY + textRise, runFontSize,
                            block.DefaultColor ?? opts.DefaultTextColor ?? global::OfficeIMO.OfficeColor.Black);
                    }
                    xCursor += s.InlineElement.Width.ToPoints() + s.JustificationAdvance;
                    content
                        .BeginText()
                        .TextLeading(defaultLeading)
                        .TextMatrix(lineXOrigin + xCursor, lineY)
                        .WordSpacing(pdfWordSpacing);
                    currentTextRise = 0D;
                    continue;
                }

                double wSeg = bidi?.Widths[si] ?? GetRichSegmentWidth(s);
                if (captureInlineForms && s.FormField != null) {
                    if (structurePage == null) throw new InvalidOperationException("Inline form text requires an active output page.");
                    if (bidi != null) xCursor = dx + bidi.VisualX[si];
                    CaptureInlineFormText(structurePage, s, lineXOrigin + xCursor, lineY,
                        block.DefaultColor ?? opts.DefaultTextColor, opts, textStructElementIndex, leadingGapAdvance);
                    xCursor += wSeg;
                    ResetRichTextSpacing(content, s.HorizontalTextScaling, s.CharacterSpacing, pdfWordSpacing);
                    content.TextMatrix(lineXOrigin + xCursor, lineY);
                    continue;
                }

                int? linkMarkedContentId = null;
                int? linkStructElementIndex = null;
                if (hasLinkTarget && wSeg > 0D && opts.TaggedStructureMode == PdfTaggedStructureMode.CatalogMarkers && structurePage != null) {
                    linkMarkedContentId = structurePage.NextMarkedContentId++;
                    PromoteTextStructureContainer(structurePage, textStructElementIndex);
                    linkStructElementIndex = structurePage.StructElements.Count;
                    structurePage.StructElements.Add(new PageStructElement {
                        MarkedContentId = linkMarkedContentId,
                        StructureType = "Link",
                        ParentElementIndex = textStructElementIndex
                    });
                }

                if (bidi != null) {
                    xCursor = dx + bidi.VisualX[si];
                    content.TextMatrix(lineXOrigin + xCursor, lineY);
                }
                double segmentStartX = xCursor;
                content.HasRightToLeftLetters = hasRightToLeftLetters;
                PdfTextShowCommand textCommand = (visualRtl?[si] ?? bidi?.Commands?[si] ?? EncodeRichSegmentText(s, opts, null, null)).WithSourceText(s.ReplacementText);
                // Imported layout uses design-unit advances while PDF widths are
                // rounded. Anchor each run before those differences accumulate
                // across paint boundaries or reach later inline decorations.
                if (opts.UseFontUnitTextLayout || s.StartsPositionedPiece || HasRichTextSpacing(s.HorizontalTextScaling, s.CharacterSpacing)) {
                    content.TextMatrix(lineXOrigin + xCursor, lineY);
                }
                if (HasRichTextSpacing(s.HorizontalTextScaling, s.CharacterSpacing)) {
                    ApplyRichTextSpacing(content, s.HorizontalTextScaling, s.CharacterSpacing, pdfWordSpacing);
                }
                if (s.StartsRun) content.RestartGlyphGrid();
                if (s.BlockStart is { } blockStart) content.RestartGlyphGridAt(blockStart);
                bool outlined = s.Effects is { Outline: true };
                if (s.Effects is { Shadow: true } && s.Text.Length > 0)
                    AppendRunShadow(runShadows ??= new StringBuilder(), s, textCommand, fontRes, runFontSize, syntheticOblique, syntheticBold, textRise, lineXOrigin + xCursor, lineY);
                PdfRunSoftShadow? softShadow = s.Text.Length > 0 ? s.Effects?.SoftShadow : null;
                if (softShadow != null) content.GridGlyphs = new List<(PdfGlyphInfo, double, double)>();
                if (linkMarkedContentId.HasValue) {
                    content.EndText();
                    if (textMarkedContentOpen) {
                        AppendMarkedContentEnd(sb, markedContentId);
                        textMarkedContentOpen = false;
                    }

                    AppendMarkedContentBegin(sb, "Link", linkMarkedContentId);
                    content
                        .BeginText()
                        .TextLeading(defaultLeading)
                        .TextMatrix(lineXOrigin + xCursor, lineY)
                        .WordSpacing(pdfWordSpacing)
                        .Font(fontRes, runFontSize, syntheticOblique, syntheticBold: syntheticBold);
                    if (Math.Abs(textRise) > 0.0001) {
                        content.TextRise(textRise);
                    }

                    content
                        .FillColor(color ?? global::OfficeIMO.OfficeColor.Black)
                        .TextOutline(outlined)
                        .ShowText(textCommand, runFontSize, textRise, suppressRunActualText);
                    ResetRichTextSpacing(content, s.HorizontalTextScaling, s.CharacterSpacing, pdfWordSpacing);
                    content.EndText();
                    AppendMarkedContentEnd(sb, linkMarkedContentId);
                    content
                        .BeginText()
                        .TextLeading(defaultLeading)
                        .TextMatrix(lineXOrigin + xCursor + wSeg, lineY)
                        .WordSpacing(pdfWordSpacing);
                    if (Math.Abs(textRise) > 0.0001) {
                        content.TextRise(0);
                    }

                    currentTextRise = 0;
                } else {
                    content.TextOutline(outlined).ShowText(textCommand, runFontSize, textRise, suppressRunActualText).TextOutline(false);
                    ResetRichTextSpacing(content, s.HorizontalTextScaling, s.CharacterSpacing, pdfWordSpacing);
                }

                if (softShadow != null) {
                    AppendRunSoftShadow(runShadows ??= new StringBuilder(), s, softShadow, textCommand, opts, fontRes, runFontSize, syntheticOblique, syntheticBold, textRise,
                        lineXOrigin + segmentStartX, lineY, content.GridGlyphs!);
                    content.GridGlyphs = null;
                }

                double baselineY = lineY + textRise;

                AddSegmentTextRules(ref textRules, s, textCommand, opts, lineXOrigin + segmentStartX, wSeg, baselineY, runFontSize, defaultRuleColor);
                if (hasLinkTarget) {
                    var fontForMetrics = s.Font;
                    double asc = GetAscenderForOptions(fontForMetrics, s.NamedFont, runFontSize, opts);
                    double desc = GetDescenderForOptions(fontForMetrics, s.NamedFont, runFontSize, opts);
                    double x1 = lineXOrigin + segmentStartX;
                    double x2 = x1 + wSeg;
                    double y1 = baselineY - desc;
                    double y2 = baselineY + asc;
                    AddRichTextLinkAnnotation(annots, structurePage, x1, y1, x2, y2, s.Uri, s.DestinationName, s.Contents, linkStructElementIndex,
                        afterTab: s.LeadingIsTab && s.LeadingTabLeader == PdfTabLeaderStyle.None && FollowsSameLink(segs, si));
                }
                if (s.LayoutAnchor != null) {
                    var (above, below) = GetRichLineBand(lines[li], s, runFontSize, opts);
                    double x1 = lineXOrigin + segmentStartX;
                    double x2 = x1 + wSeg;
                    // A preserved-whitespace fragment has no text; its positioned advance, justification included, is its extent.
                    if (s.Text.Length == 0 && wSeg <= 0D && s.LeadingSpace && leadingGapAdvance > 0D) {
                        x1 = lineXOrigin + leadingGapStartX;
                        x2 = x1 + leadingGapAdvance;
                    }
                    AddLayoutAnchorRectangle(annots, s.LayoutAnchor, x1, lineY - below, x2, lineY + above, lineInterval, anchorStructure);
                }
                // The logical space before this word is on its right.
                if (visualRtl != null && s.LeadingSpace) {
                    content.TextMatrix(lineXOrigin + dx + bidi!.GapX[si], lineY)
                        .ShowText(EncodeTextShowCommand(" ", s.Font, s.NamedFont, opts, s.FeatureSettings,
                            fontMetricScale: s.FontMetricScale), runFontSize, textRise);
                }
                xCursor += wSeg;
            }

            if (segs.Count > 0 && segs[segs.Count - 1].EndingSpaces is { } endingSpaces) {
                // A line of a right-to-left paragraph ends on the left.
                bool leftwards = bidiParagraphLevels[li] is { } paragraphLine && (paragraphLine.Level & 1) == 1;
                double endX = leftwards ? dx + (bidi?.VisualX.Min() ?? 0D) : bidi != null ? dx + bidi.VisualX.Zip(bidi.Widths, (start, width) => start + width).Max() : xCursor;
                foreach (RichSeg space in endingSpaces) {
                    // Spaces of a run that reads the other way do not stand at the end of the line.
                    if (space.Embedding is { } embedding && embedding.RightToLeft != leftwards) break;
                    double width = Math.Min(space.LeadingAdvance, leftwards ? endX : lineWidthUsed - endX);
                    if (width <= 0D) break;
                    AddLeadingTextRules(ref textRules, space, opts, lineXOrigin + (leftwards ? endX - width : endX), width, lineY, defaultRuleColor, baselineFont ?? ChooseNormal(opts.DefaultFont));
                    endX += leftwards ? -width : width;
                }
            }

            if (segs.Count > 0 && segs.Any(static seg => seg.EndsWithTextSeparator)) {
                RichSeg last = segs[segs.Count - 1];
                if (last.InlineElement != null && fontPage != null)
                    MarkPageRichTextFont(fontPage, opts, last.Font, last.NamedFont);
                if (last.TextSeparatorStyle is { } separatorStyle) last = separatorStyle;
                string separatorFontResource = GetFontResourceName(last.Font, last.NamedFont, ChooseNormal(opts.DefaultFont));
                double separatorFontSize = EffectiveRichFontSize(last.FontSize, last.Baseline);
                double separatorTextRise = TextRiseForBaseline(last.FontSize, last.Baseline) + last.LineAlignmentRise;
                // After a picture or a link the text of the line has to be opened again.
                EnsureTextMarkedContentOpen(sb, content, ref textMarkedContentOpen, structurePage, textStructElementIndex,
                    structureType, defaultLeading, lineXOrigin + xCursor, lineY, pdfWordSpacing, separatorFontResource,
                    opts.NeedsSyntheticOblique(last.Font, last.NamedFont), opts.NeedsSyntheticBold(last.Font, last.NamedFont), separatorFontSize,
                    currentTextRise, last.Color ?? block.DefaultColor ?? opts.DefaultTextColor ?? global::OfficeIMO.OfficeColor.Black, isLinkLeadingWhitespace: false);
                content.Font(separatorFontResource, separatorFontSize, opts.NeedsSyntheticOblique(last.Font, last.NamedFont), syntheticBold: opts.NeedsSyntheticBold(last.Font, last.NamedFont));
                if (Math.Abs(separatorTextRise - currentTextRise) > 0.0001) {
                    content.TextRise(separatorTextRise);
                    currentTextRise = separatorTextRise;
                }

                content.ShowText(EncodeTextShowCommand(" ", last.Font, last.NamedFont, opts, last.FeatureSettings, fontMetricScale: last.FontMetricScale), separatorFontSize, separatorTextRise, suppressRunActualText);
            }

            if (lineActualText != null) {
                content.BreakTextRun();
                sb.Append("EMC\n");
            }

            if (Math.Abs(currentTextRise) > 0.0001) {
                content.TextRise(0);
            }

            yOffset += li < lineHeights.Count ? lineHeights[li] : defaultLeading;
        }
        content
            .WordSpacing(0)
            .EndText();
        if (textMarkedContentOpen) {
            AppendMarkedContentEnd(sb, markedContentId);
        }
        if (optionalBreakText) EndOptionalBreakText(sb, block, logicalRows, opts, xOrigin, startY, widthUsed, fontSize);
        if (foregroundGraphicsState != null) {
            new ContentStreamBuilder(sb).RestoreState();
        }

        if (foregroundGroup != null && sb.Length > foregroundStart) {
            string paint = sb.ToString(foregroundStart, sb.Length - foregroundStart);
            sb.Length = foregroundStart;
            AppendInGroup(foregroundGroup, sb, paint);
        }

        if (runShadows != null) {
            // Shadows repeat the text, so they lie behind it as decoration that readers skip.
            var shadows = new StringBuilder();
            AppendArtifactBegin(shadows, enabled: true);
            shadows.Append(runShadows);
            AppendArtifactEnd(shadows, enabled: true);
            sb.Insert(foregroundStart, shadows.ToString());
        }

        if (textRules != null) {
            if (decorationGraphicsState != null) new ContentStreamBuilder(sb).SaveState().GraphicsState(decorationGraphicsState);
            AppendTextRules(sb, textRules, markedContentId.HasValue, opts);
            if (decorationGraphicsState != null) new ContentStreamBuilder(sb).RestoreState();
        }

        AppendRichBarTabDecorations(sb, lines, lineHeights, opts, startY, fontSize, defaultLeading,
            xOrigin, firstLineXOverride, lineXOffsets, lineTopGaps, baselineFont,
            paragraphSpacingAfter, paragraphSpacingBefore, markedContentId.HasValue, decorationGraphicsState, barClipFrame);

        // A picture can overlap later text after the cell turns its text axes.
        // Preserve its logical structure position while painting the upright image above that text.
        if (uprightCellImages != null) sb.Append(uprightCellImages);
    }

    private static bool UsesSimpleFontText(RichSeg segment, PdfCreateOptions options) {
        if (segment.InlineElement != null) return false;
        if (segment.NamedFont is PdfNamedFontFace named &&
            (options.TryGetNamedFontProgram(named, out _) || options.TryGetNamedOpenTypeCffFontProgram(named, out _))) return false;
        return !options.TryGetEmbeddedStandardFontProgram(segment.Font, out _) &&
            !options.TryGetEmbeddedStandardOpenTypeCffFontProgram(segment.Font, out _);
    }

    private static int? FindStructElementIndex(LayoutResult.Page? structurePage, int? markedContentId, string? structureType) {
        if (structurePage == null || !markedContentId.HasValue || string.IsNullOrWhiteSpace(structureType)) {
            return null;
        }

        // Generated page MCIDs have one primary owner; fresh text and figures append it last.
        int latestIndex = structurePage.StructElements.Count - 1;
        if (latestIndex >= 0) {
            PageStructElement latest = structurePage.StructElements[latestIndex];
            if (latest.MarkedContentId == markedContentId &&
                string.Equals(latest.StructureType, structureType, StringComparison.Ordinal)) {
                return latestIndex;
            }
        }

        for (int i = 0; i < structurePage.StructElements.Count; i++) {
            PageStructElement element = structurePage.StructElements[i];
            if (element.MarkedContentId == markedContentId &&
                string.Equals(element.StructureType, structureType, StringComparison.Ordinal)) {
                return i;
            }
        }

        return null;
    }

    private static void EnsureTextMarkedContentOpen(
        StringBuilder sb,
        ContentStreamBuilder content,
        ref bool textMarkedContentOpen,
        LayoutResult.Page? structurePage,
        int? textStructElementIndex,
        string? structureType,
        double defaultLeading,
        double x,
        double y,
        double wordSpacing,
        string fontRes,
        bool syntheticOblique,
        bool syntheticBold,
        double fontSize,
        double textRise,
        global::OfficeIMO.OfficeColor fillColor,
        bool isLinkLeadingWhitespace) {
        if (textMarkedContentOpen ||
            structurePage == null ||
            !textStructElementIndex.HasValue ||
            string.IsNullOrWhiteSpace(structureType)) {
            return;
        }

        if (textStructElementIndex.Value < 0 || textStructElementIndex.Value >= structurePage.StructElements.Count) {
            return;
        }

        content.EndText();
        int markedContentId = structurePage.NextMarkedContentId++;
        PageStructElement element = structurePage.StructElements[textStructElementIndex.Value];
        if (!element.MarkedContentId.HasValue) {
            structurePage.StructElements.Add(new PageStructElement {
                MarkedContentId = markedContentId,
                StructureType = "Span",
                ParentElementIndex = textStructElementIndex,
                IsLinkLeadingWhitespace = isLinkLeadingWhitespace
            });
        } else {
            if (element.AdditionalMarkedContentIds == null) {
                element.AdditionalMarkedContentIds = new System.Collections.Generic.List<int>();
            }
            element.AdditionalMarkedContentIds.Add(markedContentId);
        }

        AppendMarkedContentBegin(sb, structureType, markedContentId);
        content
            .BeginText()
            .TextLeading(defaultLeading)
            .TextMatrix(x, y)
            .WordSpacing(wordSpacing)
            .Font(fontRes, fontSize, syntheticOblique, syntheticBold: syntheticBold)
            .FillColor(fillColor);
        if (Math.Abs(textRise) > 0.0001) {
            content.TextRise(textRise);
        }

        textMarkedContentOpen = true;
    }

    private static void BeginRichTextObject(ContentStreamBuilder content, double leading, double wordSpacing, string fontRes,
        double fontSize, bool syntheticOblique, bool syntheticBold, global::OfficeIMO.OfficeColor? color, double textRise) {
        content
            .BeginText()
            .TextLeading(leading)
            .WordSpacing(wordSpacing)
            .Font(fontRes, fontSize, syntheticOblique, syntheticBold: syntheticBold)
            .FillColor(color ?? global::OfficeIMO.OfficeColor.Black);
        if (Math.Abs(textRise) > 0.0001) content.TextRise(textRise);
    }

    private static void AppendMarkedContentBegin(StringBuilder sb, string? structureType, int? markedContentId) {
        if (!markedContentId.HasValue || string.IsNullOrWhiteSpace(structureType)) {
            return;
        }

        sb.Append('/')
            .Append(structureType)
            .Append(" << /MCID ")
            .Append(markedContentId.Value.ToString(CultureInfo.InvariantCulture))
            .Append(" >> BDC\n");
    }

    private static void AppendMarkedContentEnd(StringBuilder sb, int? markedContentId) {
        if (markedContentId.HasValue) {
            sb.Append("EMC\n");
        }
    }

    // Whether the text before a segment is part of the same link.
    private static bool FollowsSameLink(List<RichSeg> line, int index) {
        int previous = index - 1;
        while (previous >= 0 && line[previous].Text.Length == 0 && line[previous].InlineElement == null) previous--;
        return previous >= 0 && line[previous].Uri == line[index].Uri && line[previous].DestinationName == line[index].DestinationName;
    }

    private static void AddRichTextLinkAnnotation(System.Collections.Generic.List<LinkAnnotation> annots, LayoutResult.Page? structurePage, double x1, double y1, double x2, double y2, string? uri, string? destinationName, string? contents, int? structElementIndex, bool afterTab) {
        // Optional breaks and other non-painting runs retain their logical text,
        // but have no clickable area. Do not serialize or merge empty rectangles.
        if (x2 <= x1 || y2 <= y1) { return; }
        // The anchor rectangles of a linked run lie between the parts of its link.
        int last = annots.Count - 1;
        while (last >= 0 && annots[last].LayoutAnchor != null) last--;
        if (last >= 0) {
            LinkAnnotation previous = annots[last];
            double gap = x1 - previous.X2;
            bool sameTarget =
                string.Equals(previous.Uri, uri, System.StringComparison.Ordinal) &&
                string.Equals(previous.DestinationName, destinationName, System.StringComparison.Ordinal) &&
                string.Equals(previous.Contents, contents, System.StringComparison.Ordinal);
            bool sameLine =
                Math.Abs(previous.Y1 - y1) <= 0.5D &&
                Math.Abs(previous.Y2 - y2) <= 0.5D;
            if (sameTarget && sameLine && gap >= -0.25D && (gap <= 18D || afterTab)) {
                if (structElementIndex.HasValue && previous.StructElementIndex.HasValue && structurePage != null) {
                    if (!TryMergeLinkStructureElements(structurePage, previous.StructElementIndex.Value, structElementIndex.Value)) {
                        annots.Add(new LinkAnnotation { X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Uri = uri, DestinationName = destinationName, Contents = contents, StructElementIndex = structElementIndex });
                        return;
                    }
                } else if (structElementIndex.HasValue || previous.StructElementIndex.HasValue) {
                    annots.Add(new LinkAnnotation { X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Uri = uri, DestinationName = destinationName, Contents = contents, StructElementIndex = structElementIndex });
                    return;
                }

                annots[last] = new LinkAnnotation {
                    X1 = previous.X1,
                    Y1 = Math.Min(previous.Y1, y1),
                    X2 = Math.Max(previous.X2, x2),
                    Y2 = Math.Max(previous.Y2, y2),
                    Uri = uri,
                    DestinationName = destinationName,
                    Contents = contents,
                    StructElementIndex = previous.StructElementIndex
                };
                return;
            }
        }

        annots.Add(new LinkAnnotation { X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Uri = uri, DestinationName = destinationName, Contents = contents, StructElementIndex = structElementIndex });
    }

    // The room a line takes on its page, with the spacing before a paragraph's first and after its last line. Heights of
    // table cell lines hold that spacing already, together with the spacing before the paragraph below. The height of a line
    // that moved below a floating object holds the gap above it, which is not the line's.
    private static (double Top, double Bottom) GetRichLineInterval(List<List<RichSeg>> lines, List<double> lineHeights, int index, double top,
        double gap, double leading, double spacingBefore, double spacingAfter) {
        double bottom = top - (index < lineHeights.Count ? lineHeights[index] : leading + gap);
        top -= gap;
        if (index + 1 < lines.Count) {
            if (lines[index + 1] is RichLine { IsFirstParagraphLine: true } below) bottom += below.BarSpacingBefore;
        } else bottom -= spacingAfter;
        return (top + (index == 0 ? spacingBefore : 0D) + (lines[index] is RichLine { IsFirstParagraphLine: true } first ? first.BarSpacingBefore : 0D), bottom);
    }

    /// <summary>
    /// Records where an anchored run was laid out. The rectangle travels with the page's link
    /// annotations so clipping and transforms apply to it, and the page moves it to its anchor list.
    /// </summary>
    private static void AddLayoutAnchorRectangle(System.Collections.Generic.List<LinkAnnotation> annots, string anchor, double x1, double y1, double x2, double y2, (double Top, double Bottom) line, PageStructElement? structure) {
        if (y2 <= y1) return;
        for (int index = annots.Count - 1; index >= 0; index--) {
            LinkAnnotation previous = annots[index];
            if (previous.LayoutAnchor == null) break;
            if (!string.Equals(previous.LayoutAnchor, anchor, System.StringComparison.Ordinal)) continue;
            if (Math.Abs(previous.Y1 - y1) <= 0.5D && Math.Abs(previous.Y2 - y2) <= 0.5D && x1 >= previous.X1 - 0.25D && x1 - previous.X2 <= 18D) {
                previous.X2 = Math.Max(previous.X2, x2);
                return;
            }
            break;
        }
        annots.Add(new LinkAnnotation { X1 = x1, Y1 = y1, X2 = Math.Max(x1, x2), Y2 = y2, LayoutAnchor = anchor, LineAbove = line.Top - y2, LineBelow = y1 - line.Bottom, StructureParentElement = structure });
    }

    private static bool TryMergeLinkStructureElements(LayoutResult.Page structurePage, int targetStructElementIndex, int mergedStructElementIndex) {
        if (targetStructElementIndex < 0 || targetStructElementIndex >= structurePage.StructElements.Count ||
            mergedStructElementIndex < 0 || mergedStructElementIndex >= structurePage.StructElements.Count ||
            mergedStructElementIndex > targetStructElementIndex + 2 ||
            mergedStructElementIndex <= targetStructElementIndex ||
            mergedStructElementIndex != structurePage.StructElements.Count - 1) {
            return false;
        }

        PageStructElement target = structurePage.StructElements[targetStructElementIndex];
        PageStructElement merged = structurePage.StructElements[mergedStructElementIndex];
        // Geometric proximity does not make links logically adjacent. Moving a later
        // MCID across a Span or into another paragraph would reorder tagged content.
        if (target.ParentElementIndex != merged.ParentElementIndex) {
            return false;
        }
        PageStructElement? whitespace = null;
        if (mergedStructElementIndex == targetStructElementIndex + 2) {
            whitespace = structurePage.StructElements[targetStructElementIndex + 1];
            if (!whitespace.IsLinkLeadingWhitespace || !whitespace.MarkedContentId.HasValue ||
                whitespace.ParentElementIndex != target.ParentElementIndex) {
                return false;
            }
        }
        if (merged.MarkedContentId.HasValue) {
            if (target.AdditionalMarkedContentIds == null) {
                target.AdditionalMarkedContentIds = new System.Collections.Generic.List<int>();
            }

            // A word's own leading space belongs between the two word MCIDs. It
            // can join that Link, but unrelated text must keep its separate owner.
            if (whitespace != null) target.AdditionalMarkedContentIds.Add(whitespace.MarkedContentId!.Value);
            target.AdditionalMarkedContentIds.Add(merged.MarkedContentId.Value);
        }

        structurePage.StructElements.RemoveAt(mergedStructElementIndex);
        if (whitespace != null) structurePage.StructElements.RemoveAt(targetStructElementIndex + 1);
        return true;
    }

}
