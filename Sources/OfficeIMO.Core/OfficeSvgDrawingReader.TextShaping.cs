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
            if (parts.Count + (separate ? runs.Count - cursor.OptionalRuns : cursor.OptionalRuns) > MaximumTextRuns) return false;
        }
        // Repeated text with many directions would multiply its pieces, so past a limit the rest of the document keeps it whole.
        // Letters that are placed one by one count as well, and past the limit they are placed without shaping.
        if (!references.TryChargeTextPieces(separate ? CountSvgCharacters(text) : parts.Count - 1)) return false;
        if (!separate) cursor.OptionalRuns += parts.Count - 1;

        for (int index = 0; index < parts.Count; index++) {
            SvgTextFontRun part = parts[index];
            OfficePreparedTextShaping? shaping = ShapeSvgText(part, style, references, ref unsupported);
            double width = shaping?.Measure(fontSize) ?? part.Width;
            IReadOnlyList<SvgShapedLetter> letters = separate
                ? SplitPlacedSvgLetters(SplitShapedSvgLetters(part.Text, shaping, fontSize, style, fonts, MaximumTextRuns + cursor.OptionalRuns - runs.Count + 1, references.CancellationToken),
                    positioning, fontSize, style, fonts, references.CancellationToken)
                : new[] { new SvgShapedLetter(part.Text, CountSvgCharacters(part.Text), width, part.Program, shaping) };
            foreach (SvgShapedLetter letter in letters) {
                if (cursor.IsFull(runs)) {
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

    /// <summary>Takes joined letters apart where a letter inside the shape has its own x or y, as browsers do.</summary>
    private static IReadOnlyList<SvgShapedLetter> SplitPlacedSvgLetters(IReadOnlyList<SvgShapedLetter> letters, SvgTextPositioning? positioning,
        double fontSize, in SvgPaintContext style, OfficeFontFaceCollection fonts, CancellationToken cancellationToken) {
        if (positioning == null) return letters;
        var placed = new List<SvgShapedLetter>(letters.Count);
        int offset = 0;
        foreach (SvgShapedLetter letter in letters) {
            if (positioning.PlacesInside(offset, letter.Characters))
                placed.AddRange(SplitShapedSvgLetters(letter.Text, null, fontSize, style, fonts, int.MaxValue, cancellationToken));
            else placed.Add(letter);
            offset += letter.Characters;
        }
        return placed;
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
            // Ordinary text is all there, and counting it could replace the whole picture with an image that cannot be searched.
            if (approximated && RequiresPaintedTextOutline(style)
                && (OfficeTextElements.ContainsCombiningMark(part.Text) || OfficeArabicTextShaper.RequiresLamAlefLigatureShaping(part.Text))) unsupported++;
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

    private static OfficeTextDirection ResolveSvgLineDirection(in SvgPaintContext style, string text) =>
        style.PlaintextBidi || style.AncestorPlaintextBidi || style.TextDirection == OfficeTextDirection.Auto
            ? OfficeTextElements.ResolveBaseDirection(text)
            : style.TextDirection;

    /// <summary>Puts the runs of one line in the order they are seen. Every run keeps the distance its dx moved it.</summary>
    private static void ReorderSvgTextRuns(IReadOnlyList<SvgTextRun> runs, string logicalText, OfficeTextDirection direction) {
        if (ResolveSvgVisualOrder(runs, logicalText, direction, out int[] levels) is not { } order) return;
        double pen = runs[0].X - runs[0].InlineShift;
        foreach (int index in order) {
            SvgTextRun run = runs[index];
            if ((levels[index] & 1) != 0) {
                if (runs.Count > 1) run.TextDirection = OfficeTextDirection.RightToLeft;
                // Word spacing belongs to the space, which lies left of its word here. Browsers keep letter spacing on the right.
                if (run.Text.EndsWith(" ", StringComparison.Ordinal)) run.LeadingSpace = run.InlineAdvance - run.Width;
            }
            run.MoveHorizontally(pen + run.LeadingSpace + run.InlineShift - run.X);
            pen += run.InlineAdvance;
        }
    }

    /// <summary>Returns the runs from left to right, or null when no text reads from right to left.</summary>
    private static int[]? ResolveSvgVisualOrder(IReadOnlyList<SvgTextRun> runs, string logicalText, OfficeTextDirection direction, out int[] runLevels) {
        runLevels = Array.Empty<int>();
        if (runs.Count == 0 || direction != OfficeTextDirection.RightToLeft && !OfficeUnicodeBidi.ContainsRightToLeft(logicalText)) return null;
        int[] scalars = OfficeUnicodeBidi.ToScalars(logicalText, out int[] starts);
        byte[] levels = OfficeUnicodeBidi.Resolve(scalars, direction == OfficeTextDirection.RightToLeft ? 1 : 0).GetLineLevels(0, scalars.Length);
        runLevels = new int[runs.Count];
        int scalar = 0, end = 0;
        for (int index = 0; index < runs.Count; index++) {
            end += runs[index].Text.Length;
            int level = int.MaxValue;
            for (; scalar < scalars.Length && starts[scalar] < end; scalar++) level = Math.Min(level, levels[scalar]);
            runLevels[index] = level == int.MaxValue ? 0 : level;
        }
        return OfficeUnicodeBidi.ReorderItems(runLevels).ToArray();
    }
}
