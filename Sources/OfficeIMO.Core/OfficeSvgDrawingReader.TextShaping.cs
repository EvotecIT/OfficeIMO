namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    // Letters that a font joins into one shape. Longer clusters keep the letters apart.
    private const int MaximumShapedClusterLetters = 16;

    /// <summary>One letter, or the letters that the font joins into one shape, with its own advance.</summary>
    private readonly struct SvgShapedLetter {
        internal SvgShapedLetter(string text, int characters, double width, IOfficeFontProgram? program, OfficePreparedTextShaping? shaping) {
            Text = text;
            Characters = characters;
            Width = width;
            Program = program;
            Shaping = shaping;
        }

        internal string Text { get; }
        internal int Characters { get; }
        internal double Width { get; }
        internal IOfficeFontProgram? Program { get; }
        internal OfficePreparedTextShaping? Shaping { get; }
    }

    /// <summary>
    /// Adds text that needs joined letters, marks or another direction. Every stretch of one direction and font is
    /// shaped as a whole, so letters that are placed on their own keep their joined forms.
    /// </summary>
    private static bool TryAddShapedTextRuns(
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
        double trailingSpace) {
        if (!OfficeManagedTextShaper.RequiresComplexLayout(text) || OfficeTextElements.ContainsBidiControl(text)) return false;
        double fontSize = Math.Max(0.1D, style.FontSize);
        double letterSpacing = style.LetterSpacing.Value, wordSpacing = style.WordSpacing.Value;
        bool separate = positioning?.RequiresPerCharacterRuns == true || letterSpacing != 0D;
        // The direction of text that needs no shaping is resolved when the whole text is painted.
        if (!separate && !NeedsSvgShaping(text)) return false;
        OfficeTextDirection baseDirection = style.PlaintextBidi || style.AncestorPlaintextBidi ? OfficeTextDirection.Auto : style.TextDirection;
        var parts = new List<SvgTextFontRun>();
        foreach (OfficeBidiTextRun bidi in OfficeBidiTextResolver.ResolveRuns(text, baseDirection, references.CancellationToken)) {
            parts.AddRange(ResolveSvgTextFontRuns(bidi.Text, fontSize, style, fonts, bidi.Direction, visualOrder: false, references.CancellationToken));
            // Text that changes direction this often stays in one piece.
            if (runs.Count + parts.Count > MaximumTextRuns) return false;
        }
        // Repeated text with many directions would multiply its pieces, so the rest of the document keeps it whole.
        if (!separate && !references.TryChargeTextPieces(parts.Count - 1)) {
            unsupported++;
            return false;
        }

        for (int index = 0; index < parts.Count; index++) {
            SvgTextFontRun part = parts[index];
            OfficePreparedTextShaping? shaping = ShapeSvgText(part, style, references, ref unsupported);
            double width = shaping?.Measure(fontSize) ?? part.Width;
            IReadOnlyList<SvgShapedLetter> letters = separate
                ? SplitShapedSvgLetters(part.Text, shaping, fontSize, style, fonts, MaximumTextRuns - runs.Count + 1, references.CancellationToken)
                : new[] { new SvgShapedLetter(part.Text, CountSvgCharacters(part.Text), width, part.Program, shaping) };
            foreach (SvgShapedLetter letter in letters) {
                if (runs.Count >= MaximumTextRuns) {
                    ReportTextRunLimit(ref cursor, ref unsupported);
                    return true;
                }
                double rotation = positioning?.Apply(ref cursor, viewX, viewY) ?? 0D;
                double baseline = ResolveTextBaseline(cursor.Baseline, fontSize, style.AlignmentBaseline ?? style.DominantBaseline) - baselineShift;
                // Letter spacing would tear joined letters apart, so only the characters between them take it.
                double spacing = OfficeTextElements.ContainsJoiningScript(letter.Text) ? 0D : letterSpacing;
                double advance = letter.Width + (separate ? spacing + (letter.Text == " " ? wordSpacing : 0D) : index == parts.Count - 1 ? trailingSpace : 0D);
                var run = new SvgTextRun(letter.Text, cursor.X, baseline, letter.Width, fontSize, cursor.Chunk, style.TextAnchor,
                    style, transform, letter.Program, rotation, cursor.X, baseline, inlineAdvance: advance) {
                    Shaping = letter.Shaping,
                    InlineShift = cursor.Shift,
                    ResolvedDirection = part.Direction
                };
                // A piece of the text no longer shows the direction that the whole text resolves to.
                if (separate || parts.Count > 1) run.TextDirection = part.Direction;
                runs.Add(run);
                cursor.X += advance;
                cursor.HasText = true;
                positioning?.Advance(letter.Characters);
            }
        }
        return true;
    }

    /// <summary>Counts the characters that take their own value from x, y, dx, dy and rotate, combining marks included.</summary>
    private static int CountSvgCharacters(string text) {
        int count = text.Length;
        foreach (char unit in text) if (char.IsLowSurrogate(unit)) count--;
        return count;
    }

    private static bool NeedsSvgShaping(string text) =>
        OfficeTextElements.ContainsJoiningScript(text) || OfficeTextElements.ContainsCombiningMark(text) || OfficeTextElements.ContainsShapingRequiredScript(text);

    /// <summary>Shapes text of one font and direction with the shared shaper, or returns null where the font or script needs more.</summary>
    private static OfficePreparedTextShaping? ShapeSvgText(SvgTextFontRun part, in SvgPaintContext style, SvgElementReferenceRegistry references, ref int unsupported) {
        // Hebrew without marks stays plain text, which every PDF reader can search.
        if (part.Direction == OfficeTextDirection.RightToLeft && !NeedsSvgShaping(part.Text)) return null;
        if (part.Program is not IOfficeBoundedFontProgram program || program.ProvidesComplexTextLayout
            || !string.Equals(OfficeArabicTextShaper.ToLogicalText(part.Text), part.Text, StringComparison.Ordinal)) return null;
        var request = new OfficeTextShapingRequest(
            part.Text, program.DisplayName ?? style.FontFamily, references.FontDataForShaping(program), program.IsOpenTypeCff, program.UnitsPerEm,
            part.Direction, language: null, references.CancellationToken, program.CollectionIndex,
            (program as IOfficeVariableFontProgram)?.VariationCoordinatesForShaping, cloneFontData: false, fontProgramCacheKey: program);
        OfficeTextShapingResult? shaped = OfficeManagedTextShapingProvider.Instance.ShapeText(request);
        // Fonts with more rules than the shared shaper reads still get joined letters, without their own alternates.
        bool approximated = shaped == null;
        shaped ??= OfficeManagedTextShapingProvider.Instance.ShapeDiagnosedFallback(request, includeSimpleJoining: true);
        if (shaped == null) return null;
        try {
            var prepared = new OfficePreparedTextShaping(program, part.Text, shaped, references.CancellationToken, references.CffOperationBudget)
                .WithSynthesizedStyle(style.FontStyle, part.FaceStyle);
            double width = prepared.Measure(Math.Max(0.1D, style.FontSize));
            if (width <= 0D || double.IsNaN(width) || double.IsInfinity(width)) return null;
            if (approximated && (OfficeTextElements.ContainsCombiningMark(part.Text) || OfficeArabicTextShaper.RequiresLamAlefLigatureShaping(part.Text))) unsupported++;
            return prepared;
        } catch (ArgumentException) {
            // Color glyphs and glyphs without one source position are drawn as ordinary text.
            return null;
        }
    }

    /// <summary>Cuts shaped text between its letters in reading order, without shaping the pieces again. Stops after the letters that can still be shown.</summary>
    private static IReadOnlyList<SvgShapedLetter> SplitShapedSvgLetters(string text, OfficePreparedTextShaping? shaping, double fontSize,
        in SvgPaintContext style, OfficeFontFaceCollection fonts, int maximumLetters, CancellationToken cancellationToken) {
        IReadOnlyList<string> elements = OfficeTextElements.Split(text);
        var letters = new List<SvgShapedLetter>(elements.Count);
        if (shaping != null) {
            int start = 0, index = 0;
            while (index < elements.Count && letters.Count < maximumLetters) {
                OfficePreparedTextShaping? slice = null;
                int length = 0, count = 0;
                while (slice == null && count < MaximumShapedClusterLetters && index + count < elements.Count) {
                    length += elements[index + count++].Length;
                    shaping.TrySlice(start, length, out slice);
                }
                if (slice == null) break;
                letters.Add(new SvgShapedLetter(slice.Text, CountSvgCharacters(slice.Text), Math.Max(0D, slice.Measure(fontSize)), slice.Program, slice));
                start += length;
                index += count;
            }
            if (index == elements.Count || letters.Count >= maximumLetters) return letters;
            letters.Clear();
        }
        foreach (string element in elements) {
            if (letters.Count >= maximumLetters) break;
            double width = MeasureSvgText(element, fontSize, style, fonts, out IOfficeFontProgram? program, cancellationToken);
            letters.Add(new SvgShapedLetter(element, CountSvgCharacters(element), width, program, null));
        }
        return letters;
    }

    /// <summary>Puts the runs of one line in the order they are seen. Every run keeps the distance its dx moved it.</summary>
    private static void ReorderSvgTextRuns(IReadOnlyList<SvgTextRun> runs, string logicalText, OfficeTextDirection direction) {
        if (runs.Count < 2 || direction != OfficeTextDirection.RightToLeft && !OfficeUnicodeBidi.ContainsRightToLeft(logicalText)) return;
        int[] scalars = OfficeUnicodeBidi.ToScalars(logicalText, out int[] starts);
        byte[] levels = OfficeUnicodeBidi.Resolve(scalars, direction == OfficeTextDirection.RightToLeft ? 1 : 0).GetLineLevels(0, scalars.Length);
        var runLevels = new int[runs.Count];
        int scalar = 0, end = 0;
        for (int index = 0; index < runs.Count; index++) {
            end += runs[index].Text.Length;
            int level = int.MaxValue;
            for (; scalar < scalars.Length && starts[scalar] < end; scalar++) level = Math.Min(level, levels[scalar]);
            runLevels[index] = level == int.MaxValue ? 0 : level;
        }
        double pen = runs[0].X - runs[0].InlineShift;
        SvgTextRun? previous = null;
        foreach (int index in OfficeUnicodeBidi.ReorderItems(runLevels)) {
            SvgTextRun run = runs[index];
            // Gaps of textLength lie between the letters as they are seen, not after each one in reading order. Only the last
            // letter in reading order has none of its own.
            if (previous?.SpreadGroup != null && previous.SpreadGroup == run.SpreadGroup) pen += previous.SpreadGap != 0D ? previous.SpreadGap : run.SpreadGap;
            run.MoveHorizontally(pen + run.InlineShift - run.X);
            pen += run.InlineAdvance - run.SpreadGap;
            previous = run;
        }
    }
}
