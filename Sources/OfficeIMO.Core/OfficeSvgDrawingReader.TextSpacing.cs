namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    [Flags]
    private enum SvgTextDecorationLine {
        None = 0,
        Underline = 1,
        Overline = 2,
        LineThrough = 4
    }

    /// <summary>A letter-spacing or word-spacing value. An em value waits for the font size of its element.</summary>
    private readonly struct SvgTextSpacing {
        private readonly bool _em;

        private SvgTextSpacing(double value, bool em) {
            Value = value;
            _em = em;
        }

        internal double Value { get; }

        internal SvgTextSpacing Resolve(double fontSize) => _em ? new SvgTextSpacing(Value * fontSize, false) : this;

        internal static bool TryParse(string value, ref SvgTextSpacing spacing) {
            if (value.Equals("inherit", StringComparison.OrdinalIgnoreCase) || value.Equals("unset", StringComparison.OrdinalIgnoreCase)) return true;
            if (value.Equals("normal", StringComparison.OrdinalIgnoreCase) || value.Equals("initial", StringComparison.OrdinalIgnoreCase)) {
                spacing = default;
                return true;
            }
            if (!TryTextPositionLength(value, 1D, 1D, out double length, out bool percentage)) return false;
            char last = char.ToLowerInvariant(value[value.Length - 1]);
            bool em = percentage || value.EndsWith("em", StringComparison.OrdinalIgnoreCase) || last == 'x' && value.EndsWith("ex", StringComparison.OrdinalIgnoreCase);
            spacing = new SvgTextSpacing(length, em);
            return true;
        }
    }

    /// <summary>Reads a font size that depends on the parent size, the root size or the medium size of 16 pixels.</summary>
    private static bool TryRelativeSvgFontSize(string value, double inheritedSize, double rootSize, out double result) {
        string normalized = value.ToLowerInvariant();
        result = normalized switch {
            "xx-small" => 9D,
            "x-small" => 10D,
            "small" => 13D,
            "medium" => 16D,
            "large" => 18D,
            "x-large" => 24D,
            "xx-large" => 32D,
            "xxx-large" => 48D,
            "smaller" => inheritedSize / 1.2D,
            "larger" => inheritedSize * 1.2D,
            _ => 0D
        };
        if (result > 0D) return true;
        double unit;
        int suffix;
        if (normalized.EndsWith("%", StringComparison.Ordinal)) { unit = inheritedSize / 100D; suffix = 1; }
        else if (normalized.EndsWith("rem", StringComparison.Ordinal)) { unit = rootSize; suffix = 3; }
        else if (normalized.EndsWith("em", StringComparison.Ordinal)) { unit = inheritedSize; suffix = 2; }
        else if (normalized.EndsWith("ex", StringComparison.Ordinal)) { unit = inheritedSize / 2D; suffix = 2; }
        else return false;
        if (HasSeparatedSvgNumericSuffix(normalized, suffix) ||
            !OfficeCssNumber.TryParse(normalized.Substring(0, normalized.Length - suffix), out double number)) return false;
        result = number * unit;
        return result > 0D && !double.IsInfinity(result);
    }

    /// <summary>A parent's lines also run under its children, so an element can only add lines.</summary>
    private static bool TryApplySvgTextDecoration(string value, ref SvgPaintContext style) {
        SvgTextDecorationLine lines = SvgTextDecorationLine.None;
        bool known = false;
        foreach (string token in value.ToLowerInvariant().Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)) {
            switch (token) {
                case "underline": lines |= SvgTextDecorationLine.Underline; known = true; break;
                case "overline": lines |= SvgTextDecorationLine.Overline; known = true; break;
                case "line-through": lines |= SvgTextDecorationLine.LineThrough; known = true; break;
                case "none": case "initial": case "unset": case "inherit": known = true; break;
            }
        }
        style.TextDecoration = style.InheritedTextDecoration | lines;
        return known;
    }

    private static OfficeTransform SvgTextRunTransform(SvgTextRun run) =>
        Math.Abs(run.RotationDegrees) <= 0.0000001D
            ? run.Transform
            : OfficeTransform.RotateDegrees(run.RotationDegrees, run.RotationCenterX, run.RotationCenterY).Then(run.Transform);

    // The lines of decorated text, in em, as browsers draw them when the text does not set them.
    private const double SvgTextLineThickness = 0.1D;

    private static IEnumerable<double> SvgTextLineOffsets(SvgTextDecorationLine lines) {
        if ((lines & SvgTextDecorationLine.Underline) != 0) yield return 0.052D;
        if ((lines & SvgTextDecorationLine.Overline) != 0) yield return -1D;
        if ((lines & SvgTextDecorationLine.LineThrough) != 0) yield return -0.351D;
    }

    private static void AddSvgTextDecorationLines(OfficeDrawing drawing, SvgTextRun run, OfficeTransform transform) {
        foreach (double offset in SvgTextLineOffsets(run.Style.TextDecoration)) {
            OfficeShape line = OfficeShape.Rectangle(Math.Max(0.0001D, run.Width), run.FontSize * SvgTextLineThickness);
            line.FillColor = run.Style.Fill;
            line.StrokeColor = null;
            line.FillOpacity = run.Style.FillOpacity * run.Style.Opacity;
            var positioned = new OfficeDrawingShape(line, run.X, run.Baseline + run.FontSize * offset);
            ApplyTransform(positioned, transform);
            drawing.AddShapeForClippedRendering(positioned.Shape, positioned.X, positioned.Y);
        }
    }

    /// <summary>Adds the lines of outlined text in the winding direction of its letters, so they fill together.</summary>
    private static void AddSvgTextDecorationContours(SvgTextRun run, List<List<OfficePoint>> contours) {
        if (run.Style.TextDecoration == SvgTextDecorationLine.None || run.Width <= 0D) return;
        double area = 0D;
        foreach (List<OfficePoint> contour in contours) {
            double signed = 0D;
            for (int index = 0; index < contour.Count; index++) {
                OfficePoint a = contour[index], b = contour[(index + 1) % contour.Count];
                signed += a.X * b.Y - b.X * a.Y;
            }
            if (Math.Abs(signed) > Math.Abs(area)) area = signed;
        }
        foreach (double offset in SvgTextLineOffsets(run.Style.TextDecoration)) {
            double left = run.X, right = run.X + run.Width / run.GlyphScale;
            double top = run.Baseline + run.FontSize * offset, bottom = top + run.FontSize * SvgTextLineThickness;
            var line = new List<OfficePoint> { new OfficePoint(left, top), new OfficePoint(right, top), new OfficePoint(right, bottom), new OfficePoint(left, bottom) };
            if (area < 0D) line.Reverse();
            contours.Add(line);
        }
    }

    /// <summary>Adds one run per word, because only the spaces between them grow.</summary>
    private static void AddWordSpacedTextRuns(
        string text,
        SvgPaintContext style,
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
        double spacing = style.WordSpacing.Value;
        style.WordSpacing = default;
        for (int start = 0; start < text.Length;) {
            int space = text.IndexOf(' ', start);
            int end = space < 0 ? text.Length : space + 1;
            if (cursor.IsFull(runs)) {
                ReportTextRunLimit(ref cursor, ref unsupported);
                return;
            }
            AddHorizontalTextRuns(text.Substring(start, end - start), style, fonts, references, transform, baselineShift,
                positioning, viewX, viewY, runs, ref cursor, ref unsupported, trailingSpace: space >= 0 ? spacing : 0D);
            start = end;
        }
    }

    /// <summary>
    /// Spreads the letters of an element over its textLength. A difference of a few percent only comes from another
    /// font than the author's, so the run then stays whole and its letters are scaled.
    /// </summary>
    private static bool TryApplyTextLengthSpacing(
        IList<SvgTextRun> runs,
        int firstRun,
        double authoredLength,
        OfficeFontFaceCollection fonts,
        SvgElementReferenceRegistry references,
        IList<SvgTextPathLayout> textPaths,
        SvgContentSafetyTextObserver? observer,
        ref SvgTextCursor cursor) {
        double origin = runs[firstRun].X;
        double natural = 0D;
        int count = 0, total = 0;
        var letters = new List<SvgTextRun>();
        for (int index = firstRun; index < runs.Count; index++) {
            SvgTextRun run = runs[index];
            if (run.IsVertical || run.GlyphScale != 1D && run.LengthOwner == null || run.Chunk != runs[firstRun].Chunk) return false;
            natural = Math.Max(natural, run.X + run.InlineAdvance - origin);
            // Text that a child already fitted to its own length only moves as a whole.
            int runLetters = run.LengthOwner == null ? Math.Max(1, OfficeTextElements.Split(run.Text).Count) : 1;
            if (run.LengthOwner == null || index == firstRun || run.LengthOwner != runs[index - 1].LengthOwner) count += runLetters;
            total += runLetters;
            if (firstRun + total > MaximumTextRuns) return false;
        }
        // One letter has no gap to spread.
        if (count < 2) return true;
        double difference = authoredLength - natural;
        if (natural <= 0D || Math.Abs(difference) <= natural * 0.03D) return false;
        // A font can join several letters into one shape, which leaves fewer gaps than the letters have.
        var pieces = new IReadOnlyList<SvgShapedLetter>?[runs.Count - firstRun];
        int gapCount = -1;
        for (int index = firstRun; index < runs.Count; index++) {
            SvgTextRun run = runs[index];
            if (run.LengthOwner == null && OfficeTextElements.Split(run.Text).Count > 1)
                pieces[index - firstRun] = SplitShapedSvgLetters(run.Text, run.Shaping, run.FontSize, run.Style, fonts, int.MaxValue, references.CancellationToken);
            if (run.LengthOwner == null || index == firstRun || run.LengthOwner != runs[index - 1].LengthOwner) gapCount += pieces[index - firstRun]?.Count ?? 1;
        }
        if (gapCount < 1) return true;
        // Nothing below gives up, because the runs change from here on.
        var firstLetters = new int[runs.Count - firstRun + 1];
        // Letters measured on their own can add up to another length, so the text after them moves.
        double moved = 0D, end = origin;
        var gaps = new List<int>();
        int gap = -1;
        System.Xml.Linq.XElement? lastOwner = null;
        for (int index = firstRun; index < runs.Count; index++) {
            SvgTextRun run = runs[index];
            firstLetters[index - firstRun] = firstRun + letters.Count;
            if (pieces[index - firstRun] is not { } split) {
                if (run.LengthOwner == null || run.LengthOwner != lastOwner) gap++;
                lastOwner = run.LengthOwner;
                gaps.Add(gap);
                run.X += moved;
                run.RotationCenterX += moved;
                letters.Add(run);
                end = Math.Max(end, run.X + run.InlineAdvance);
                continue;
            }
            lastOwner = null;
            double x = run.X + moved;
            SvgTextRun? previous = null;
            foreach (SvgShapedLetter element in split) {
                // The width of a letter from shaped text already holds its kerning.
                if (previous is { Shaping: null }) {
                    double kerning = SvgLetterKerning(previous, element.Text, element.Program, element.Width);
                    previous.InlineAdvance += kerning;
                    x += kerning;
                }
                previous = Letter(run, element, x);
                letters.Add(previous);
                gaps.Add(++gap);
                x += element.Width;
            }
            moved = x - run.X - run.InlineAdvance;
            end = Math.Max(end, x);
        }
        firstLetters[runs.Count - firstRun] = firstRun + letters.Count;
        // The gaps lie between the letters as they are seen, so only the last one on the right has none after it.
        string text = string.Concat(letters.Select(letter => letter.Text));
        int[] order = ResolveSvgVisualOrder(letters, text, ResolveSvgLineDirection(letters[0].Style, text), out _) ?? Enumerable.Range(0, letters.Count).ToArray();
        // Other text can lie between the parts of a fitted child, which adds a gap.
        gapCount = Enumerable.Range(1, order.Length - 1).Count(index => gaps[order[index - 1]] != gaps[order[index]]);
        double shift = (origin + authoredLength - end) / gapCount;
        for (int index = 0; index < textPaths.Count; index++) {
            SvgTextPathLayout path = textPaths[index];
            if (path.FirstRun >= firstRun) textPaths[index] = new SvgTextPathLayout(path.Element, firstLetters[path.FirstRun - firstRun], firstLetters[path.EndRun - firstRun]);
        }
        while (runs.Count > firstRun) runs.RemoveAt(runs.Count - 1);
        for (int index = 0; index < letters.Count; index++) {
            letters[index].MoveHorizontally(shift * gaps[index]);
            runs.Add(letters[index]);
        }
        for (int index = 1; index < order.Length; index++) {
            if (gaps[order[index - 1]] != gaps[order[index]]) letters[order[index - 1]].InlineAdvance += shift;
        }
        cursor.X = origin + authoredLength;
        return true;

        SvgTextRun Letter(SvgTextRun run, in SvgShapedLetter element, double x) {
            var letter = new SvgTextRun(element.Text, x, run.Baseline, element.Width, run.FontSize, run.Chunk, run.Anchor, run.Style, run.Transform, element.Program,
                run.RotationDegrees, x + (run.RotationCenterX - run.X), run.RotationCenterY) {
                PathShift = run.PathShift, InlineShift = run.InlineShift, Shaping = element.Shaping,
                ResolvedDirection = run.ResolvedDirection, TextDirection = run.TextDirection
            };
            observer?.Transfer(run, letter);
            return letter;
        }
    }

    /// <summary>Spaces lie on their side with the letters around them, so they keep their own width.</summary>
    private static bool IsUprightInVerticalSvgText(string glyph, bool alwaysSideways, bool alwaysUpright) =>
        !alwaysSideways && (alwaysUpright || glyph != " " && OfficeTextElements.IsVerticalMixedOrientationUpright(glyph));

    /// <summary>Keeps letters that lie on their side together, so they are shaped and measured as one run.</summary>
    private static IEnumerable<string> SplitVerticalSvgText(string text, bool whole, bool alwaysSideways, bool alwaysUpright) {
        var sideways = new System.Text.StringBuilder();
        foreach (string glyph in OfficeTextElements.Split(text)) {
            bool upright = IsUprightInVerticalSvgText(glyph, alwaysSideways, alwaysUpright);
            if (whole && !upright) {
                sideways.Append(glyph);
                continue;
            }
            if (sideways.Length > 0) {
                yield return sideways.ToString();
                sideways.Clear();
            }
            yield return glyph;
        }
        if (sideways.Length > 0) yield return sideways.ToString();
    }

    /// <summary>Splits the font shorthand into the properties that the reader draws.</summary>
    private static bool TryExpandSvgFontShorthand(string value, out IReadOnlyList<KeyValuePair<string, string>> longhands) {
        var result = new List<KeyValuePair<string, string>>();
        longhands = result;
        string style = "normal", weight = "normal", stretch = "normal";
        int cursor = 0;
        while (cursor < value.Length) {
            while (cursor < value.Length && IsSvgCssWhitespace(value[cursor])) cursor++;
            int start = cursor;
            while (cursor < value.Length && !IsSvgCssWhitespace(value[cursor])) cursor++;
            string token = value.Substring(start, cursor - start);
            string lower = token.ToLowerInvariant();
            if (lower is "normal" or "small-caps") continue;
            if (lower is "italic" or "oblique") { style = lower; continue; }
            if (lower is "bold" or "bolder" or "lighter" || lower.Length == 3 && lower.EndsWith("00", StringComparison.Ordinal) && char.IsDigit(lower[0])) { weight = lower; continue; }
            if (lower.EndsWith("condensed", StringComparison.Ordinal) || lower.EndsWith("expanded", StringComparison.Ordinal)) { stretch = lower; continue; }
            int slash = token.IndexOf('/');
            string size = slash < 0 ? token : token.Substring(0, slash);
            string family = value.Substring(cursor).Trim();
            string? lineHeight = slash < 0 ? null : token.Substring(slash + 1);
            if (slash < 0 && family.StartsWith("/", StringComparison.Ordinal)) {
                lineHeight = string.Empty;
                family = family.Substring(1).TrimStart();
            }
            if (lineHeight?.Length == 0) {
                int stop = 0;
                while (stop < family.Length && !IsSvgCssWhitespace(family[stop])) stop++;
                lineHeight = family.Substring(0, stop);
                family = family.Substring(stop).Trim();
            }
            if (family.Length == 0 || !TryRelativeSvgFontSize(size, 16D, 16D, out _) && !TrySvgFontSize(size, out _)) return false;
            result.Add(new KeyValuePair<string, string>("font-style", style));
            result.Add(new KeyValuePair<string, string>("font-weight", weight));
            result.Add(new KeyValuePair<string, string>("font-stretch", stretch));
            result.Add(new KeyValuePair<string, string>("font-size", size));
            result.Add(new KeyValuePair<string, string>("line-height", lineHeight ?? "normal"));
            result.Add(new KeyValuePair<string, string>("font-family", family));
            return true;
        }
        return false;
    }
}
