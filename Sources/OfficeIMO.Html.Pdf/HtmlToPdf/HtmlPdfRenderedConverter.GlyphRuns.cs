using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    /// <summary>
    /// Writes shaped runs as text from their embedded fonts, at the positions the outlines would have. Returns false
    /// without painting when a run has a font that a PDF cannot embed, or no glyph of its own.
    /// </summary>
    private static bool TryAddGlyphRuns(PdfCore.PdfPageCanvas canvas, HtmlRenderText visual, RegisteredWebFonts webFonts,
        IReadOnlyList<OutlinedFontRun> runs, OutlinedLineMetrics lineMetrics, IReadOnlyList<double> lineHeights,
        IReadOnlyList<double> baselineOffsets, double frameWidth, double textX, double scaleX, double resolvedAdvance,
        bool asSpan, bool logicalTextOwned, bool suppressLink, bool preservePositionedFrame, ClipBounds? logicalClip,
        CancellationToken cancellationToken) {
        double size = visual.Font.Size, pointSize = size * PointsPerCssPixel;
        if (global::OfficeIMO.OfficeLength.Points(pointSize) <= global::OfficeIMO.OfficeLength.Zero
            || scaleX <= 0D || double.IsNaN(scaleX) || double.IsInfinity(scaleX)) return false;
        var placedRuns = new OfficePlacedGlyph[runs.Count][];
        for (int index = 0; index < runs.Count; index++) {
            if (!TryPlaceRun(runs[index], size, webFonts.OutlineBudget.EmbeddedCffOperationBudget, webFonts.VariationWork, cancellationToken, out placedRuns[index])) return false;
        }
        bool replacesText = false;
        for (int index = 0; index < runs.Count && !replacesText; index++)
            replacesText = PdfCore.PdfCanvasGlyphRun.NeedsReplacementText(RunText(runs[index]), placedRuns[index]);

        var pdfRuns = new List<PdfCore.PdfCanvasGlyphRun>(runs.Count);
        var sourceText = new System.Text.StringBuilder();
        double cursor = 0D;
        for (int index = 0; index < runs.Count; index++) {
            OutlinedFontRun run = runs[index];
            if (!webFonts.TryGetEmbeddedFace(run.Program, cancellationToken, out PdfCore.PdfNamedFontFace face)) return false;
            string text = RunText(run);
            sourceText.Append(text);

            double shear = 0D, shift = 0D;
            if (run.SimulateItalic) {
                double runTop = lineMetrics.Baseline - baselineOffsets[index];
                double pivot = runTop + (preservePositionedFrame ? size : lineHeights[index]) - lineMetrics.Baseline;
                shear = preservePositionedFrame ? OfficeSyntheticTextStyle.ItalicOffset(1D, 0D) : SyntheticItalicShear * scaleX;
                shift = pivot * shear;
            }
            // The writer thickens a glyph on both sides of its outline.
            if (run.SimulateBold) shift += OfficeSyntheticTextStyle.BoldOffset(size) / 2D;
            pdfRuns.Add(new PdfCore.PdfCanvasGlyphRun(face, (visual.X + textX + cursor * scaleX + shift) * PointsPerCssPixel, text,
                run.ShapingResult?.Direction == OfficeTextDirection.RightToLeft, placedRuns[index], size, run.SimulateBold, shear,
                shift * PointsPerCssPixel, visual.FontPalette));
            cursor += run.Advance;
        }

        PdfCore.PdfCanvasTextStructureRole role = asSpan
            ? PdfCore.PdfCanvasTextStructureRole.Span
            : MapStructureRole(visual.SemanticRole);
        void AddGlyphs(PdfCore.PdfPageCanvas target) {
            target.GlyphRuns(new PdfCore.PdfCanvasGlyphRunsItem(visual.X * PointsPerCssPixel, visual.Y * PointsPerCssPixel,
                (visual.Y + lineMetrics.Baseline) * PointsPerCssPixel, pointSize, scaleX, visual.Color, role,
                visual.SemanticSourceOrder, pdfRuns) {
                StrokeColor = visual.Outline?.Color, StrokeWidth = (visual.Outline?.Width ?? 0D) * PointsPerCssPixel
            });
            AddGlyphRunDecorationsAndLink(target, visual, lineMetrics, frameWidth, textX, resolvedAdvance, suppressLink);
        }

        // Readers put one run from right to left in order themselves, and would turn its replacement text around once more.
        bool readsRightToLeft = pdfRuns.Count == 1 && pdfRuns[0].RightToLeft;
        bool interactive = !suppressLink && !string.IsNullOrEmpty(visual.LinkUri);
        if (logicalTextOwned) {
            AddGlyphs(canvas);
        } else if (interactive || replacesText || !readsRightToLeft && PdfCore.PdfExternalTextShaper.ContainsRightToLeftCharacter(visual.Text) || !string.Equals(sourceText.ToString(), visual.Text, StringComparison.Ordinal)
            || IsClippedCarrier(visual, textX, resolvedAdvance, logicalClip)) {
            AddOutlinedLogicalTextReplacement(canvas, visual, textX, resolvedAdvance, asSpan, logicalClip, AddGlyphs);
        } else {
            AddGlyphs(canvas);
        }
        return true;
    }

    private static string RunText(OutlinedFontRun run) => run.ShapingResult == null ? run.Text : run.ShapedText!;

    private static bool TryPlaceRun(OutlinedFontRun run, double size, OfficeCffOperationBudget budget, OfficeTrueTypeVariations.WorkBudget work, CancellationToken cancellationToken,
        out OfficePlacedGlyph[] glyphs) {
        glyphs = Array.Empty<OfficePlacedGlyph>();
        if (run.Program is not IOfficeGlyphRunFontProgram program) return false;
        bool placed = run.PreparedShaping is OfficePreparedTextShaping prepared
            ? prepared.TryPlaceGlyphs(size, cancellationToken, out glyphs)
            : program.TryPlaceGlyphs(RunText(run), run.ShapingResult, size, cancellationToken, out glyphs);
        if (!placed || glyphs.Length == 0) return false;
        foreach (OfficePlacedGlyph glyph in glyphs) {
            cancellationToken.ThrowIfCancellationRequested();
            // SVG and paint graphs need the outlined path's drawing budget. Simple palette layers stay embedded.
            if (glyph.GlyphId == 0 || run.Program is OfficeTrueTypeFont color && color.NeedsArtworkBudget(glyph.GlyphId)
                || run.Program is OfficeTrueTypeFont trueType && !trueType.CanEmbedGlyph(glyph.GlyphId, work, cancellationToken)
                || run.Program is OfficeOpenTypeCffFont cff && !cff.CanEmbedGlyph(glyph.GlyphId, budget, cancellationToken)) return false;
        }
        return true;
    }

    private static bool IsClippedCarrier(HtmlRenderText visual, double textX, double advance, ClipBounds? logicalClip) {
        if (!logicalClip.HasValue || !logicalClip.Value.ConstrainToSurface) return false;
        double height = Math.Max(0.01D, Math.Min(visual.Height, visual.Font.Size));
        var carrier = logicalClip.Value.ConstrainLogicalRectangle(visual.X + textX, visual.Y, advance, height);
        return carrier.X != visual.X + textX || carrier.Y != visual.Y || carrier.Width != advance || carrier.Height != height;
    }

    private static void AddGlyphRunDecorationsAndLink(PdfCore.PdfPageCanvas canvas, HtmlRenderText visual,
        OutlinedLineMetrics lineMetrics, double frameWidth, double textX, double resolvedAdvance, bool suppressLink) {
        double x = visual.X * PointsPerCssPixel, y = visual.Y * PointsPerCssPixel;
        double width = Math.Max(0.01D, Math.Max(frameWidth, textX + resolvedAdvance));
        double height = Math.Max(0.01D, Math.Max(visual.Height, lineMetrics.TextTop + lineMetrics.LineHeight));
        OfficeDrawing? decoration = CreateTextDecoration(visual, lineMetrics, budget: null, width, height, textX, 0D, resolvedAdvance);
        if (decoration != null) {
            canvas.Drawing(decoration, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y),
                global::OfficeIMO.OfficeLength.Points(width * PointsPerCssPixel), global::OfficeIMO.OfficeLength.Points(height * PointsPerCssPixel),
                style: new PdfCore.PdfDrawingStyle { Decorative = true });
        }
        if (suppressLink || string.IsNullOrWhiteSpace(visual.Text) || string.IsNullOrEmpty(visual.LinkUri)) return;
        if (IsFragmentLink(visual.LinkUri)) {
            canvas.LinkToNamedDestination(MapNamedDestination(visual.LinkUri!.Substring(1)),
                global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y),
                global::OfficeIMO.OfficeLength.Points(width * PointsPerCssPixel), global::OfficeIMO.OfficeLength.Points(height * PointsPerCssPixel),
                visual.Text);
            return;
        }
        OfficeShape area = OfficeShape.Rectangle(width * PointsPerCssPixel, height * PointsPerCssPixel);
        area.FillColor = null;
        area.StrokeColor = null;
        canvas.Shape(area, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y),
            style: new PdfCore.PdfDrawingStyle { Decorative = true }, linkUri: visual.LinkUri, linkContents: visual.Text);
    }

    // Lines under embedded text are not outlines, so they have no budget.
    private static OfficeDrawing? CreateTextDecoration(HtmlRenderText visual, OutlinedLineMetrics lineMetrics, OutlinedTextBudget? budget,
        double drawingWidth, double drawingHeight, double x, double offsetY, double advance) {
        double thickness = Math.Max(0.5D, visual.Font.Size / 16D);
        var commands = new List<OfficePathCommand>();
        if (visual.Font.IsUnderline)
            AppendRectangle(commands, x, lineMetrics.TextTop + (lineMetrics.LineHeight * 0.86D) + offsetY, advance, thickness, budget);
        if (visual.Font.IsStrikethrough)
            AppendRectangle(commands, x, lineMetrics.TextTop + (lineMetrics.LineHeight * 0.52D) + offsetY, advance, thickness, budget);
        if (commands.Count == 0) return null;
        var drawing = new OfficeDrawing(drawingWidth, drawingHeight);
        var path = OfficeShape.Path(drawingWidth, drawingHeight, commands);
        path.FillColor = visual.DecorationColor;
        path.FillRule = OfficeFillRule.NonZero;
        path.StrokeColor = null;
        drawing.AddShape(path, 0D, 0D);
        return drawing;
    }

    /// <summary>Embeds the font programs of placed glyph runs under names of their own, once for each program.</summary>
    private sealed partial class RegisteredWebFonts {
        private readonly Dictionary<IOfficeFontProgram, PdfCore.PdfNamedFontFace?> _placedFaces = new();
        private readonly Dictionary<PdfCore.PdfNamedFontFace, PdfCore.PdfEmbeddedFontFamily> _placedFamilies = new();
        private int _placedFamilyNumber;

        /// <summary>The options of the page being composed; they are a copy of the document's from before the page.</summary>
        internal PdfCore.PdfCreateOptions? PageOptions { get; set; }

        internal OfficeTrueTypeVariations.WorkBudget VariationWork { get; } = new(16_000_000);

        internal bool TryGetEmbeddedFace(IOfficeFontProgram program, CancellationToken cancellationToken, out PdfCore.PdfNamedFontFace face) {
            if (!_placedFaces.TryGetValue(program, out PdfCore.PdfNamedFontFace? known)) {
                known = EmbedProgram(program, cancellationToken);
                _placedFaces.Add(program, known);
            }
            face = known ?? default;
            return known.HasValue && IsOnCurrentPage(known.Value);
        }

        private bool IsOnCurrentPage(PdfCore.PdfNamedFontFace face) {
            if (PageOptions == null || PageOptions.HasNamedFontData(face)) return true;
            return _placedFamilies.TryGetValue(face, out PdfCore.PdfEmbeddedFontFamily? family)
                && PageOptions.TryRegisterNamedFontFamily(family);
        }

        private PdfCore.PdfNamedFontFace? EmbedProgram(IOfficeFontProgram program, CancellationToken cancellationToken) {
            if (program is not IOfficeGlyphRunFontProgram source || !source.TryGetStaticFontData(out byte[] data, VariationWork, cancellationToken)
                || !PdfCore.PdfCreateOptions.CanEmbedPlacedFont(data, isPartial: program is OfficeTrueTypeFont { IsVariableFont: true } or OfficeOpenTypeCffFont { IsVariable: true })) return null;
            if (Options.TryFindEmbeddedFontData(data, out PdfCore.PdfNamedFontFace? registered, out byte[]? shared) && registered.HasValue)
                return registered;
            string name;
            do name = "OfficeIMO placed font " + (++_placedFamilyNumber).ToString(System.Globalization.CultureInfo.InvariantCulture);
            while (Options.HasNamedFontFamily(OfficeFontFamilyParser.Quote(name)));
            PdfCore.PdfEmbeddedFontFamily family = PdfCore.PdfEmbeddedFontFamily
                .FromOwnedFaces(name, shared ?? data, bold: null, italic: null, boldItalic: null).WithProgramFontNames();
            if (!Options.TryRegisterNamedFontFamily(family)
                || !Options.TryResolveNamedFontFace(OfficeFontFamilyParser.Quote(name), bold: false, italic: false,
                    out PdfCore.PdfNamedFontFace face, allowSubstitution: false)) return null;
            _placedFamilies.Add(face, family);
            return face;
        }
    }
}
