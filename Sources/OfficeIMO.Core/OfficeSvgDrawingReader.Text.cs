using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const int MaximumTextRuns = 4096;

    private static void AddText(
        XElement element,
        OfficeDrawing drawing,
        in SvgPaintContext style,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        var runs = new List<SvgTextRun>();
        var textPaths = new List<SvgTextPathLayout>();
        var cursor = new SvgTextCursor { Chunk = -1, X = -viewX, Baseline = -viewY, LineY = -viewY };
        bool preserve = ResolveAncestorSvgTextSpace(element, ref unsupported);
        AddTextElementRuns(element, style, paintServers, references, drawing.Fonts, transform, preserve, false, viewX, viewY,
            drawing.Width, drawing.Height, runs, textPaths, observer: null, 0D, 0D, null, 0, ref cursor, ref unsupported);
        if (runs.Count == 0) return;
        // Hidden runs can advance later visible descendants, but a wholly hidden text object has no painted font loss.
        if (references.FontTextUsageObserver != null && runs.Any(run => run.Style.VisibilityVisible)) {
            foreach (SvgTextRun run in runs) {
                references.FontTextUsageObserver(run.Text, run.Style.FontFamily, run.Style.FontFace);
            }
        }
        ApplyTextAnchors(runs);
        ApplyTextPaths(runs, textPaths, references, drawing.Fonts, viewX, viewY, observer: null, cursor.OptionalRuns, ref unsupported);
        foreach (SvgTextRun run in runs) {
            AddTextRun(
                drawing,
                run,
                paintServers,
                references,
                viewX,
                viewY,
                maximumElements,
                maximumViewportDimension,
                maximumViewportPixels,
                depth,
                ref visited,
                ref pathCommands,
                ref pathCommandLimitExceeded,
                ref unsupported);
        }
    }

    private static void AddTextElementRuns(
        XElement element,
        in SvgPaintContext inheritedStyle,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeFontFaceCollection fonts,
        OfficeTransform inheritedTransform,
        bool inheritedPreserve,
        bool resolveElement,
        double viewX,
        double viewY,
        double viewportWidth,
        double viewportHeight,
        IList<SvgTextRun> runs,
        IList<SvgTextPathLayout> textPaths,
        SvgContentSafetyTextObserver? observer,
        double inheritedBaselineShift,
        double inheritedOwnBaselineShift,
        SvgTextPositioning? inheritedPositioning,
        int depth,
        ref SvgTextCursor cursor,
        ref int unsupported) {
        if (depth > MaximumSvgNestingDepth || !HasStackForSvgLevel()) {
            unsupported++;
            return;
        }
        if (cursor.IsFull(runs)) {
            ReportTextRunLimit(ref cursor, ref unsupported);
            return;
        }

        SvgPaintContext style = resolveElement
            ? ResolvePaintContext(element, inheritedStyle, paintServers, ref unsupported)
            : inheritedStyle;
        if (!style.Displayed) {
            observer?.AssociateSubtree(element, style);
            return;
        }
        OfficeTransform transform = resolveElement
            ? ResolveTransform(element, inheritedTransform, viewX, viewY, ref unsupported)
            : inheritedTransform;
        bool preserve = inheritedPreserve;
        string? space = element.Attribute(XNamespace.Xml + "space")?.Value;
        if (!string.IsNullOrWhiteSpace(space)) {
            if (space!.Equals("preserve", StringComparison.Ordinal)) preserve = true;
            else if (space.Equals("default", StringComparison.Ordinal)) preserve = false;
            else unsupported++;
        }
        double ownBaselineShift = ResolveOwnBaselineShift(
            element,
            style.FontSize,
            style.LineHeight.Resolve(style.FontSize),
            inheritedOwnBaselineShift);
        double baselineShift = inheritedBaselineShift + ownBaselineShift;
        SvgTextPositioning? positioning = SvgTextPositioning.Create(
            element, inheritedPositioning, viewX, viewY, viewportWidth, viewportHeight, style.FontSize, ref unsupported);
        if (cursor.Chunk < 0) cursor.Chunk = 0;
        int firstRun = runs.Count;
        bool adjustLength = TryReadTextLengthAdjustment(element, out double authoredLength, out bool adjustGlyphs, ref unsupported);

        foreach (XNode node in element.Nodes()) {
            if (cursor.IsFull(runs)) {
                ReportTextRunLimit(ref cursor, ref unsupported);
                return;
            }
            if (node is XText textNode) {
                if (!references.TryChargeTextCharacters(textNode.Value.Length)) {
                    ReportTextRunLimit(ref cursor, ref unsupported);
                    return;
                }
                string text = NormalizeText(textNode.Value, preserve, ref cursor);
                if (text.Length == 0) continue;
                if (RequiresPaintedTextOutline(style) && text.Length > 4096) {
                    ReportTextRunLimit(ref cursor, ref unsupported);
                    return;
                }
                int firstTextRun = runs.Count;
                foreach (SvgCoveredText covered in SplitSvgTextByFontCoverage(text, style, fonts, references)) {
                    if (cursor.IsFull(runs)) {
                        ReportTextRunLimit(ref cursor, ref unsupported);
                        return;
                    }
                    SvgPaintContext coveredStyle = style;
                    coveredStyle.FontFamily = covered.FontFamily;
                    if (style.WritingMode != SvgWritingMode.HorizontalTb) {
                        AddVerticalTextRuns(covered.Text, coveredStyle, fonts, references, transform, baselineShift, positioning, viewX, viewY, runs, ref cursor, ref unsupported);
                    } else {
                        AddHorizontalTextRuns(covered.Text, coveredStyle, fonts, references, transform, baselineShift, positioning, viewX, viewY, runs, ref cursor, ref unsupported);
                    }
                }
                observer?.Associate(textNode, style, runs, firstTextRun);
                continue;
            }
            if (node is XElement child && child.Name.Namespace == element.Name.Namespace &&
                (child.Name.LocalName.Equals("tspan", StringComparison.OrdinalIgnoreCase) ||
                 child.Name.LocalName.Equals("a", StringComparison.OrdinalIgnoreCase))) {
                if (child.Attribute("x") != null || child.Attribute("y") != null) {
                    EndSvgTextLine(style, fonts, references, transform, baselineShift, positioning, viewX, viewY, runs, ref cursor, ref unsupported);
                }
                AddTextElementRuns(child, style, paintServers, references, fonts, transform, preserve, true, viewX, viewY,
                    viewportWidth, viewportHeight, runs, textPaths, observer, baselineShift, ownBaselineShift, positioning, depth + 1, ref cursor, ref unsupported);
            } else if (node is XElement textPath && textPath.Name.Namespace == element.Name.Namespace &&
                textPath.Name.LocalName.Equals("textPath", StringComparison.OrdinalIgnoreCase)) {
                EndSvgTextLine(style, fonts, references, transform, baselineShift, positioning, viewX, viewY, runs, ref cursor, ref unsupported);
                if (cursor.HasText) {
                    // Every path starts its own line of text.
                    cursor.Chunk++;
                    cursor.Shift = 0D;
                    cursor.X = -viewX;
                    cursor.Baseline = cursor.LineY = -viewY;
                }
                int pathStart = runs.Count;
                bool ignoredX = cursor.IgnoresX, ignoredY = cursor.IgnoresY;
                (cursor.IgnoresX, cursor.IgnoresY) = (style.WritingMode != SvgWritingMode.HorizontalTb, style.WritingMode == SvgWritingMode.HorizontalTb);
                AddTextElementRuns(textPath, style, paintServers, references, fonts, transform, preserve, true, viewX, viewY,
                    viewportWidth, viewportHeight, runs, textPaths, observer, baselineShift, ownBaselineShift, positioning, depth + 1, ref cursor, ref unsupported);
                (cursor.IgnoresX, cursor.IgnoresY) = (ignoredX, ignoredY);
                if (runs.Count > pathStart) {
                    foreach (SvgTextRun run in runs.Skip(pathStart)) run.PathShift = run.Baseline - cursor.LineY;
                    textPaths.Add(new SvgTextPathLayout(textPath, pathStart, runs.Count));
                    int discarded = 0;
                    if (textPath.NextNode != null && TryResolveTextPath(textPath, references, viewX, viewY, ref discarded, out SvgFlattenedTextPath? path, out _)
                        && path!.TryResolve(path.Length, out OfficePoint end, out _)) {
                        // Text after the path continues at its end.
                        cursor.Chunk++;
                        cursor.Shift = 0D;
                        cursor.X = end.X;
                        cursor.Baseline = cursor.LineY = end.Y;
                    }
                }
            } else if (node is XElement tref && tref.Name.Namespace == element.Name.Namespace &&
                tref.Name.LocalName.Equals("tref", StringComparison.OrdinalIgnoreCase)) {
                AddReferencedTextRuns(
                    tref, style, paintServers, references, fonts, transform, preserve, viewX, viewY,
                    viewportWidth, viewportHeight, runs, textPaths, baselineShift, ownBaselineShift,
                    positioning, observer, depth + 1, ref cursor, ref unsupported);
            } else if (node is XElement other && other.Name.Namespace == element.Name.Namespace) {
                unsupported++;
            }
        }
        if (!adjustLength || firstRun >= runs.Count) return;
        if (adjustGlyphs || !TryApplyTextLengthSpacing(runs, firstRun, authoredLength, fonts, references, textPaths, observer, ref cursor)) {
            ApplyTextLengthAdjustment(runs, firstRun, runs[firstRun].X, authoredLength, ref cursor, ref unsupported);
        }
        for (int index = firstRun; index < runs.Count; index++) runs[index].LengthOwner = element;
    }

    /// <summary>Puts a waiting space at the end of its own line, before text that starts somewhere else.</summary>
    private static void EndSvgTextLine(
        in SvgPaintContext style, OfficeFontFaceCollection fonts, SvgElementReferenceRegistry references, OfficeTransform transform,
        double baselineShift, SvgTextPositioning? positioning, double viewX, double viewY, IList<SvgTextRun> runs, ref SvgTextCursor cursor, ref int unsupported) {
        if (!cursor.PendingSpace || !cursor.HasText || cursor.IsFull(runs)) return;
        cursor.PendingSpace = false;
        if (style.WritingMode != SvgWritingMode.HorizontalTb) AddVerticalTextRuns(" ", style, fonts, references, transform, baselineShift, positioning, viewX, viewY, runs, ref cursor, ref unsupported);
        else AddHorizontalTextRuns(" ", style, fonts, references, transform, baselineShift, positioning, viewX, viewY, runs, ref cursor, ref unsupported);
        cursor.EndsWithSpace = true;
    }

    private static void AddReferencedTextRuns(
        XElement tref,
        in SvgPaintContext style,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeFontFaceCollection fonts,
        OfficeTransform transform,
        bool preserve,
        double viewX,
        double viewY,
        double viewportWidth,
        double viewportHeight,
        IList<SvgTextRun> runs,
        IList<SvgTextPathLayout> textPaths,
        double baselineShift,
        double ownBaselineShift,
        SvgTextPositioning? positioning,
        SvgContentSafetyTextObserver? observer,
        int depth,
        ref SvgTextCursor cursor,
        ref int unsupported) {
        SvgElementReferenceEntryResult entry = references.TryEnterDetailed(tref, out string referenceId, out XElement? target);
        if (entry != SvgElementReferenceEntryResult.Entered || target == null) {
            unsupported++;
            return;
        }
        try {
            long referencedLength = 0;
            foreach (XText textNode in target.DescendantNodes().OfType<XText>()) {
                referencedLength += textNode.Value.Length;
                if (referencedLength > int.MaxValue || !references.CanChargeTextCharacters((int)referencedLength)) {
                    ReportTextRunLimit(ref cursor, ref unsupported);
                    return;
                }
            }
            if (referencedLength == 0) { unsupported++; return; }
            var substitute = new XElement(tref.Name,
                tref.Attributes().Where(attribute => !attribute.Name.LocalName.Equals("href", StringComparison.Ordinal)),
                new XText(target.Value));
            AddTextElementRuns(
                substitute, style, paintServers, references, fonts, transform, preserve, true, viewX, viewY,
                viewportWidth, viewportHeight, runs, textPaths, null, baselineShift, ownBaselineShift,
                positioning, depth, ref cursor, ref unsupported);
        } finally {
            references.Exit(referenceId);
        }
    }

    private static void AddHorizontalTextRuns(
        string text,
        in SvgPaintContext style,
        OfficeFontFaceCollection fonts,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        double baselineShift,
        SvgTextPositioning? positioning,
        double viewX,
        double viewY,
        ICollection<SvgTextRun> runs,
        ref SvgTextCursor cursor,
        ref int unsupported,
        double trailingSpace = 0D) {
        double fontSize = Math.Max(0.1D, style.FontSize);
        double letterSpacing = style.LetterSpacing.Value, wordSpacing = style.WordSpacing.Value;
        if (positioning?.RequiresPerCharacterRuns != true && letterSpacing == 0D && wordSpacing != 0D && text.IndexOf(' ') >= 0) {
            AddWordSpacedTextRuns(text, style, fonts, references, transform, baselineShift, positioning, viewX, viewY, runs, ref cursor, ref unsupported);
            return;
        }
        if (TryAddShapedTextRuns(text, style, fonts, references, transform, baselineShift, positioning, viewX, viewY, runs, ref cursor, ref unsupported, trailingSpace)) return;
        if (positioning?.RequiresPerCharacterRuns != true && letterSpacing == 0D) {
            double rotation = positioning?.Apply(ref cursor, viewX, viewY) ?? 0D;
            double width = MeasureSvgText(text, fontSize, style, fonts, out IOfficeFontProgram? fontProgram, references.CancellationToken);
            double baseline = ResolveTextBaseline(cursor.Baseline, fontSize, style.AlignmentBaseline ?? style.DominantBaseline) - baselineShift;
            runs.Add(new SvgTextRun(text, cursor.X, baseline, width, fontSize, cursor.Chunk, style.TextAnchor, style, transform, fontProgram, rotation,
                inlineAdvance: width + trailingSpace) { InlineShift = cursor.Shift });
            cursor.X += width + trailingSpace;
            cursor.HasText = true;
            positioning?.Advance(CountSvgCharacters(text));
            return;
        }
        SvgTextRun? previous = null;
        foreach (string glyph in OfficeTextElements.Split(text)) {
            if (cursor.IsFull(runs)) {
                ReportTextRunLimit(ref cursor, ref unsupported);
                return;
            }
            double width = MeasureSvgText(glyph, fontSize, style, fonts, out IOfficeFontProgram? fontProgram, references.CancellationToken);
            int chunk = cursor.Chunk;
            double rotation = positioning?.Apply(ref cursor, viewX, viewY) ?? 0D;
            // A letter with its own x or y starts new text, without kerning to the letter before it.
            if (cursor.Chunk == chunk && previous != null) {
                double kerning = SvgLetterKerning(previous, glyph, fontProgram, width);
                previous.InlineAdvance += kerning;
                cursor.X += kerning;
            }
            double baseline = ResolveTextBaseline(cursor.Baseline, fontSize, style.AlignmentBaseline ?? style.DominantBaseline) - baselineShift;
            previous = new SvgTextRun(
                glyph, cursor.X, baseline, width, fontSize, cursor.Chunk, style.TextAnchor,
                style, transform, fontProgram, rotation, cursor.X, baseline,
                inlineAdvance: width + letterSpacing + (glyph == " " ? wordSpacing : 0D)) { InlineShift = cursor.Shift };
            runs.Add(previous);
            cursor.X += width + letterSpacing + (glyph == " " ? wordSpacing : 0D);
            cursor.HasText = true;
            positioning?.Advance(CountSvgCharacters(glyph));
        }
    }

    private static void AddVerticalTextRuns(
        string text,
        in SvgPaintContext style,
        OfficeFontFaceCollection fonts,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        double baselineShift,
        SvgTextPositioning? positioning,
        double viewX,
        double viewY,
        ICollection<SvgTextRun> runs,
        ref SvgTextCursor cursor,
        ref int unsupported) {
        bool rightToLeftColumns = style.WritingMode is SvgWritingMode.VerticalRl or SvgWritingMode.SidewaysRl;
        bool alwaysSideways = style.WritingMode is SvgWritingMode.SidewaysRl or SvgWritingMode.SidewaysLr
            || style.TextOrientation == SvgTextOrientation.Sideways;
        double fontSize = Math.Max(0.1D, style.FontSize);
        foreach (string glyph in SplitVerticalSvgText(text, whole: positioning?.RequiresPerCharacterRuns != true && style.LetterSpacing.Value == 0D,
                     alwaysSideways, style.TextOrientation == SvgTextOrientation.Upright)) {
            if (cursor.IsFull(runs)) {
                ReportTextRunLimit(ref cursor, ref unsupported);
                return;
            }
            double authoredRotation = positioning?.Apply(ref cursor, viewX, viewY) ?? 0D;
            double glyphWidth = MeasureSvgText(glyph, fontSize, style, fonts, out IOfficeFontProgram? fontProgram, references.CancellationToken);
            bool upright = IsUprightInVerticalSvgText(glyph, alwaysSideways, style.TextOrientation == SvgTextOrientation.Upright);
            // Sideways letters keep their own advance; upright ones take an em.
            double advance = upright ? fontSize : glyphWidth;
            double centerX = cursor.X + baselineShift;
            double centerY = cursor.Baseline + advance / 2D;
            runs.Add(new SvgTextRun(
                glyph,
                centerX - glyphWidth / 2D,
                centerY + fontSize * 0.35D,
                glyphWidth,
                fontSize,
                cursor.Chunk,
                style.TextAnchor,
                style,
                transform,
                fontProgram,
                authoredRotation + (upright ? 0D : rightToLeftColumns ? 90D : -90D),
                centerX,
                centerY,
                isVertical: true,
                inlineAdvance: advance));
            cursor.Baseline += advance + style.LetterSpacing.Value;
            cursor.HasText = true;
            positioning?.Advance(CountSvgCharacters(glyph));
        }
    }

    /// <summary>The kerning between two letters that are measured on their own, which browsers keep when they move letters apart.</summary>
    private static double SvgLetterKerning(SvgTextRun previous, string next, IOfficeFontProgram? program, double width) {
        if (program == null || !ReferenceEquals(previous.FontProgram, program) || program.ProvidesComplexTextLayout ||
            OfficeManagedTextShaper.RequiresComplexLayout(previous.Text) || OfficeManagedTextShaper.RequiresComplexLayout(next)) return 0D;
        double kerning = program.Measure(previous.Text + next, previous.FontSize) - previous.Width - width;
        return double.IsNaN(kerning) || Math.Abs(kerning) > previous.FontSize ? 0D : kerning;
    }

    private static double EstimateSvgTextWidth(string text, double fontSize) {
        double width = 0D;
        foreach (string glyph in OfficeTextElements.Enumerate(text)) {
            width += char.IsWhiteSpace(glyph, 0)
                ? fontSize * 0.33D
                : OfficeTextElements.IsVerticalMixedOrientationUpright(glyph) ? fontSize : fontSize * 0.62D;
        }
        return Math.Max(0.1D, width);
    }

    private static double MeasureSvgText(
        string text,
        double fontSize,
        in SvgPaintContext style,
        OfficeFontFaceCollection fonts,
        out IOfficeFontProgram? program,
        System.Threading.CancellationToken cancellationToken) {
        IReadOnlyList<SvgTextFontRun> parts = ResolveSvgTextFontRuns(text, fontSize, style, fonts,
            style.TextDirection, visualOrder: false, cancellationToken);
        program = parts.Count == 1 ? parts[0].Program : null;
        return parts.Sum(part => part.Width);
    }

    private static double ResolveOwnBaselineShift(
        XElement element,
        double fontSize,
        double lineHeight,
        double inheritedOwnBaselineShift) {
        string? value = element.Attribute("baseline-shift")?.Value;
        string? styleText = element.Attribute("style")?.Value;
        if (!string.IsNullOrWhiteSpace(styleText)
            && TryResolveInlineProperty(styleText!.Split(';'), "baseline-shift", IsValidBaselineShiftValue, out string? inlineValue, out _)) {
            value = inlineValue;
        }
        if (string.IsNullOrWhiteSpace(value)) return 0D;
        string normalized = value!.Trim();
        if (normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase)) return inheritedOwnBaselineShift;
        if (normalized.Equals("initial", StringComparison.OrdinalIgnoreCase)
            || normalized.Equals("unset", StringComparison.OrdinalIgnoreCase)) return 0D;
        return TryParseBaselineShift(normalized, out SvgBaselineShift shift) ? shift.Resolve(fontSize, lineHeight) : 0D;
    }

    private static bool IsValidBaselineShiftValue(string value) =>
        value.Equals("inherit", StringComparison.OrdinalIgnoreCase)
        || value.Equals("initial", StringComparison.OrdinalIgnoreCase)
        || value.Equals("unset", StringComparison.OrdinalIgnoreCase)
        || TryParseBaselineShift(value, out _);

    private static bool TryReadTextLengthAdjustment(XElement element, out double textLength, out bool adjustGlyphs, ref int unsupported) {
        textLength = 0D;
        adjustGlyphs = false;
        string? value = element.Attribute("textLength")?.Value;
        string? mode = element.Attribute("lengthAdjust")?.Value;
        if (string.IsNullOrWhiteSpace(value)) {
            if (!string.IsNullOrWhiteSpace(mode)) unsupported++;
            return false;
        }
        if (!TrySvgLength(value, out textLength) || textLength <= 0D) {
            unsupported++;
            return false;
        }
        adjustGlyphs = mode != null && mode.Trim().Equals("spacingAndGlyphs", StringComparison.OrdinalIgnoreCase);
        return true;
    }

    private static void ApplyTextLengthAdjustment(
        IList<SvgTextRun> runs,
        int firstRun,
        double origin,
        double authoredLength,
        ref SvgTextCursor cursor,
        ref int unsupported) {
        if (firstRun >= runs.Count) return;
        SvgTextRun[] adjusted = runs.Skip(firstRun).ToArray();
        double right = adjusted.Max(run => run.X + run.Width);
        double naturalLength = right - origin;
        if (naturalLength <= 0.0000001D) {
            unsupported++;
            return;
        }
        double scale = authoredLength / naturalLength;
        if (double.IsNaN(scale) || double.IsInfinity(scale) || scale <= 0.01D || scale > 100D) {
            unsupported++;
            return;
        }
        // The distance that dx moved the start of the element is not part of its length.
        double inheritedShift = adjusted[0].InlineShift;
        foreach (SvgTextRun run in adjusted) {
            run.X = origin + ((run.X - origin) * scale);
            run.Width *= scale;
            run.InlineAdvance *= scale;
            run.InlineShift = inheritedShift + (run.InlineShift - inheritedShift) * scale;
            run.GlyphScale *= scale;
            run.HasExplicitAdvance = true;
        }
        cursor.X = origin + ((cursor.X - origin) * scale);
        cursor.Shift = inheritedShift + (cursor.Shift - inheritedShift) * scale;
    }

    private static bool TryParseSvgBaseline(string value, out SvgDominantBaseline baseline) {
        baseline = SvgDominantBaseline.Alphabetic;
        switch (value.ToLowerInvariant()) {
            case "auto" or "alphabetic": return true;
            case "hanging": baseline = SvgDominantBaseline.Hanging; return true;
            case "text-before-edge" or "before-edge": baseline = SvgDominantBaseline.TextBeforeEdge; return true;
            case "middle": baseline = SvgDominantBaseline.Middle; return true;
            case "central": baseline = SvgDominantBaseline.Central; return true;
            case "text-after-edge" or "after-edge" or "ideographic": baseline = SvgDominantBaseline.TextAfterEdge; return true;
            case "mathematical": baseline = SvgDominantBaseline.Mathematical; return true;
            default: return false;
        }
    }

    private static double ResolveTextBaseline(double authoredY, double fontSize, SvgDominantBaseline baseline) {
        // Distances from the alphabetic baseline, in em, for the proportions of common text faces:
        // ascent 0.905, descent 0.212 and x-height 0.52. Middle is half the x-height, central is halfway
        // between the ascent and the descent, and hanging is four fifths of the ascent.
        return authoredY + fontSize * baseline switch {
            SvgDominantBaseline.Hanging => 0.72D,
            SvgDominantBaseline.TextBeforeEdge => 0.905D,
            SvgDominantBaseline.Middle => 0.26D,
            SvgDominantBaseline.Mathematical => 0.4525D,
            SvgDominantBaseline.Central => 0.35D,
            SvgDominantBaseline.TextAfterEdge => -0.212D,
            _ => 0D
        };
    }

    private static string NormalizeText(string raw, bool preserve, ref SvgTextCursor cursor) {
        if (preserve) {
            cursor.PendingSpace = false;
            return raw;
        }

        var builder = new StringBuilder(raw.Length);
        foreach (char character in raw) {
            if (IsSvgCssWhitespace(character)) {
                if ((cursor.HasText && !cursor.EndsWithSpace) || builder.Length > 0) cursor.PendingSpace = true;
                continue;
            }
            if (cursor.PendingSpace && (cursor.HasText || builder.Length > 0)) builder.Append(' ');
            builder.Append(character);
            cursor.PendingSpace = false;
            cursor.EndsWithSpace = false;
        }
        return builder.ToString();
    }

    private static bool ResolveAncestorSvgTextSpace(XElement element, ref int unsupported) {
        bool preserve = false;
        foreach (XElement ancestor in element.Ancestors().Reverse()) {
            string? space = ancestor.Attribute(XNamespace.Xml + "space")?.Value;
            if (string.IsNullOrWhiteSpace(space)) continue;
            if (space!.Equals("preserve", StringComparison.Ordinal)) preserve = true;
            else if (space.Equals("default", StringComparison.Ordinal)) preserve = false;
            else unsupported++;
        }
        return preserve;
    }

    private static void ReportTextRunLimit(ref SvgTextCursor cursor, ref int unsupported) {
        if (cursor.LimitReported) return;
        cursor.LimitReported = true;
        unsupported++;
    }

    private static void ApplyTextAnchors(IList<SvgTextRun> runs) {
        foreach (IGrouping<int, SvgTextRun> chunk in runs.GroupBy(run => run.Chunk)) {
            SvgTextRun first = chunk.First();
            if (first.IsVertical) {
                if (first.Anchor == "start") continue;
                double top = chunk.Min(run => run.RotationCenterY - (run.InlineAdvance / 2D));
                double bottom = chunk.Max(run => run.RotationCenterY + (run.InlineAdvance / 2D));
                double verticalShift = first.Anchor == "middle" ? -(bottom - top) / 2D : -(bottom - top);
                foreach (SvgTextRun run in chunk) {
                    run.Baseline += verticalShift;
                    run.RotationCenterY += verticalShift;
                }
                continue;
            }
            SvgTextRun[] horizontalRuns = chunk.ToArray();
            string logicalText = string.Concat(horizontalRuns.Select(run => run.Text));
            string physicalAnchor = first.Anchor;
            OfficeTextDirection direction = ResolveSvgLineDirection(first.Style, logicalText);
            // SVG text children stay in logical source order until here. Their advances and authored
            // distances stay the same when the line is put into the order it is seen in.
            ReorderSvgTextRuns(horizontalRuns, logicalText, direction);
            double left = horizontalRuns.Min(run => run.X - run.LeadingSpace);
            double right = horizontalRuns.Max(run => run.X - run.LeadingSpace + run.InlineAdvance);
            if (direction == OfficeTextDirection.RightToLeft) {
                if (physicalAnchor == "start") physicalAnchor = "end";
                else if (physicalAnchor == "end") physicalAnchor = "start";
            }
            if (physicalAnchor == "start") continue;
            double shift = physicalAnchor == "middle" ? -(right - left) / 2D : -(right - left);
            foreach (SvgTextRun run in horizontalRuns) run.MoveHorizontally(shift);
        }
    }

    private static void AddTextRun(
        OfficeDrawing drawing,
        SvgTextRun run,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        if (!run.Style.VisibilityVisible) return;
        bool requiresPaintedOutline = RequiresPaintedTextOutline(run.Style);
        if (requiresPaintedOutline) {
            if (!TryAddPaintedTextRun(
                    drawing,
                    run,
                    paintServers,
                    references,
                    viewX,
                    viewY,
                    maximumElements,
                    maximumViewportDimension,
                    maximumViewportPixels,
                    depth,
                    ref visited,
                    ref pathCommands,
                    ref pathCommandLimitExceeded,
                    ref unsupported)) {
                unsupported++;
            }
            return;
        }
        if (!run.Style.Fill.HasValue) return;
        if (run.Style.TextDecoration != SvgTextDecorationLine.None) AddSvgTextDecorationLines(drawing, run, SvgTextRunTransform(run));
        double x = run.X;
        double y = run.Baseline - run.FontSize;
        double width = run.Width;
        double height = run.FontSize * 1.25D;
        OfficeTransform textTransform = SvgTextRunTransform(run);
        if (textTransform != OfficeTransform.Identity || Math.Abs(run.GlyphScale - 1D) > 0.0000001D) {
            AddTransformedTextRun(drawing, run, textTransform, references,
                maximumViewportDimension, maximumViewportPixels, ref unsupported);
            return;
        }
        if (x + width <= 0D || y + height <= 0D || x >= drawing.Width || y >= drawing.Height) {
            unsupported++;
            return;
        }
        bool requiresViewportClip = x < 0D || y < 0D;
        if (!requiresViewportClip) {
            width = Math.Min(width, drawing.Width - x);
            height = Math.Min(height, drawing.Height - y);
            if (width <= 0D || height <= 0D) return;
        }

        OfficeColor baseColor = run.Style.Fill.Value;
        double opacity = Math.Max(0D, Math.Min(1D, run.Style.FillOpacity * run.Style.Opacity));
        OfficeColor color = OfficeColor.FromRgba(baseColor.R, baseColor.G, baseColor.B, (byte)Math.Round(baseColor.A * opacity));
        var font = new OfficeFontInfo(run.Style.FontFamily, run.FontSize, run.Style.FontFace, run.Style.FontStyle);
        OfficeDrawing target = drawing;
        try {
            double naturalWidth = width / run.GlyphScale;
            if (requiresViewportClip) {
                if (run.HasExplicitAdvance) {
                    target.AddClippedPositionedTextWithResolvedDirection(
                        run.Text, x, y, naturalWidth, height, 0D, 0D,
                        OfficeClipPath.Rectangle(drawing.Width, drawing.Height),
                        font, color, height, run.Width / run.GlyphScale, run.TextDirection);
                } else {
                    target.AddClippedPositionedTextWithNaturalAdvance(
                        run.Text, x, y, naturalWidth, height, 0D, 0D,
                        OfficeClipPath.Rectangle(drawing.Width, drawing.Height), font, color, height, run.TextDirection);
                }
            } else {
                if (run.HasExplicitAdvance) {
                    target.AddPositionedTextWithResolvedDirection(
                        run.Text, x, y, naturalWidth, height, font, color, height,
                        run.Width / run.GlyphScale, run.TextDirection);
                } else {
                    target.AddPositionedTextWithNaturalAdvance(
                        run.Text, x, y, naturalWidth, height, font, color, height, run.TextDirection);
                }
            }
            if (run.Shaping != null) target.MarkLastTextWithPreparedShaping(run.Shaping);
        } catch (ArgumentOutOfRangeException) {
            unsupported++;
        }
    }

    private static bool RequiresPaintedTextOutline(in SvgPaintContext style) =>
        style.FillGradient != null
        || style.FillRadialGradient != null
        || style.FillDeferredGradient != null
        || style.FillPattern != null
        || style.Stroke.HasValue
        || style.StrokeGradient != null
        || style.StrokeRadialGradient != null
        || style.StrokeDeferredGradient != null
        || style.StrokePattern != null;

    private sealed class SvgTextRun {
        internal string Text { get; }
        internal double X { get; set; }
        internal double Baseline { get; set; }
        internal double Width { get; set; }
        internal double GlyphScale { get; set; } = 1D;
        internal bool HasExplicitAdvance { get; set; }
        internal double FontSize { get; }
        internal int Chunk { get; }
        internal string Anchor { get; }
        internal SvgPaintContext Style { get; }
        internal OfficeTransform Transform { get; }
        internal IOfficeFontProgram? FontProgram { get; }
        internal double RotationDegrees { get; }
        internal double RotationCenterX { get; set; }
        internal double RotationCenterY { get; set; }
        internal bool IsVertical { get; }
        internal double InlineAdvance { get; set; }
        /// <summary>The element whose textLength placed the text, which its ancestors must not spread again.</summary>
        internal XElement? LengthOwner { get; set; }
        /// <summary>The distance of text on a path from the path, downwards.</summary>
        internal double PathShift { get; set; }
        internal OfficeTextDirection TextDirection { get; set; }
        /// <summary>The one direction of all letters of the run, where it is known.</summary>
        internal OfficeTextDirection? ResolvedDirection { get; set; }
        /// <summary>The joined letters and placed marks of the run.</summary>
        internal OfficePreparedTextShaping? Shaping { get; set; }
        /// <summary>The word spacing after a word that reads from right to left. It lies on the left, before the letters.</summary>
        internal double LeadingSpace { get; set; }
        /// <summary>How far dx moved the run from the place its line gives it.</summary>
        internal double InlineShift { get; set; }

        internal void MoveHorizontally(double distance) {
            X += distance;
            RotationCenterX += distance;
        }

        internal SvgTextRun(string text, double x, double baseline, double width, double fontSize, int chunk, string anchor, in SvgPaintContext style, OfficeTransform transform, IOfficeFontProgram? fontProgram,
            double rotationDegrees = 0D, double? rotationCenterX = null, double? rotationCenterY = null, bool isVertical = false, double inlineAdvance = 0D) {
            Text = text;
            X = x;
            Baseline = baseline;
            Width = width;
            FontSize = fontSize;
            Chunk = chunk;
            Anchor = anchor;
            Style = style;
            Transform = transform;
            FontProgram = fontProgram;
            RotationDegrees = rotationDegrees;
            RotationCenterX = rotationCenterX ?? x + width / 2D;
            RotationCenterY = rotationCenterY ?? baseline - fontSize / 2D;
            IsVertical = isVertical;
            InlineAdvance = inlineAdvance != 0D ? inlineAdvance : width;
            TextDirection = style.PlaintextBidi || style.AncestorPlaintextBidi
                ? OfficeTextDirection.Auto : style.TextDirection;
        }
    }

    private readonly struct SvgTextPathLayout {
        internal SvgTextPathLayout(XElement element, int firstRun, int endRun) {
            Element = element;
            FirstRun = firstRun;
            EndRun = endRun;
        }

        internal XElement Element { get; }
        internal int FirstRun { get; }
        internal int EndRun { get; }
    }

    private struct SvgTextCursor {
        internal double X;
        internal double Baseline;
        /// <summary>The last authored y, without dy.</summary>
        internal double LineY;
        /// <summary>The dx values since the text last started at a position.</summary>
        internal double Shift;
        internal int Chunk;
        internal bool HasText;
        internal bool PendingSpace;
        /// <summary>True after a space that already ends the text, so another one collapses into it.</summary>
        internal bool EndsWithSpace;
        internal bool LimitReported;
        /// <summary>The runs that only exist because text was cut into pieces of one direction and font.</summary>
        internal int OptionalRuns;
        /// <summary>Pieces have their own limit, so they never take the place of later text.</summary>
        internal readonly bool IsFull(ICollection<SvgTextRun> runs) => runs.Count - OptionalRuns >= MaximumTextRuns;
        /// <summary>Text on a path only has a position along the path, so it ignores the other coordinate.</summary>
        internal bool IgnoresX, IgnoresY;
    }
}
