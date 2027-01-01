namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static readonly PdfStandardFont[] FallbackFontSlotFamilies = new[] {
        PdfStandardFont.Helvetica,
        PdfStandardFont.TimesRoman,
        PdfStandardFont.Courier
    };

    private static void CountLayoutControls(string text, ref int count) {
        for (int index = 0; index < text.Length; index++) {
            char ch = text[index];
            if (ch is not ('\r' or '\n' or '\t')) continue;
            if (count >= MaximumTextLayoutLines)
                throw new System.IO.InvalidDataException("PDF text exceeds the 100,000-layout-control limit.");
            count++;
            if (ch == '\r' && index + 1 < text.Length && text[index + 1] == '\n') index++;
        }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage(
        "Performance",
        "CA1859:Use concrete types when possible",
        Justification = "Callers expose read-only run collections and should not depend on the mutable implementation.")]
    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> NormalizeFallbackRuns(System.Collections.Generic.IEnumerable<PdfTextRun> runs, PdfStandardFont baseFont, PdfCreateOptions? options) {
        Guard.NotNull(runs, nameof(runs));
        // The overwhelmingly common case is that every run renders with the selected font and no run
        // needs fallback expansion, so the result equals the input. Allocate the copy only when a run
        // actually expands; otherwise return the source list untouched. NOTE: in the no-expansion case
        // this returns the caller's own IReadOnlyList instance, so the result is read-only by contract
        // (all callers only enumerate it) and must not be mutated. This avoids a per-call
        // List<PdfTextRun>+array on every table cell and paragraph measurement/wrap.
        System.Collections.Generic.IReadOnlyList<PdfTextRun> source =
            runs as System.Collections.Generic.IReadOnlyList<PdfTextRun>
            ?? new System.Collections.Generic.List<PdfTextRun>(runs);
        source = SpacePageNumberEnds(source);
        source = ApplyInheritedRunFontStyle(source, baseFont);
        source = ApplyImportedScriptGeometry(source, baseFont, options);
        source = SplitKernedRunsAtOptionalHyphens(source, options);
        int layoutControls = 0;
        for (int runIndex = 0; runIndex < source.Count; runIndex++) {
            PdfTextRun run = source[runIndex];
            if (run.InlineElement != null) continue;
            CountLayoutControls(run.Text ?? string.Empty, ref layoutControls);
        }
        System.Collections.Generic.List<PdfTextRun>? normalized = null;
        for (int index = 0; index < source.Count; index++) {
            PdfTextRun run = source[index];
            System.Collections.Generic.IReadOnlyList<PdfTextRun>? expansion = ResolveRunFallbackExpansion(run, baseFont, options);
            if (expansion == null) {
                if (options != null && run.InlineElement == null && !string.IsNullOrEmpty(run.Text)
                    && !options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out _)) {
                    // Later runs share the same font resource slots. Protect a
                    // directly selected face before planning their fallbacks.
                    options.MarkEmbeddedFallbackFontFamilySlotUsed(ResolveFontForRun(run, baseFont));
                }
                normalized?.Add(run);
                continue;
            }

            if (normalized == null) {
                normalized = new System.Collections.Generic.List<PdfTextRun>(source.Count);
                for (int prior = 0; prior < index; prior++) {
                    normalized.Add(source[prior]);
                }
            }

            if (!run.ContributesLineBoxDescent && !string.IsNullOrEmpty(run.Text)) AddFallbackLabelRuns(normalized, source, index, expansion);
            else normalized.AddRange(expansion);
        }

        return normalized ?? source;
    }

    // Gives the space after a page number to the character that is the last one now.
    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> SpacePageNumberEnds(System.Collections.Generic.IReadOnlyList<PdfTextRun> source) {
        System.Collections.Generic.List<PdfTextRun>? result = null;
        for (int index = 0; index < source.Count; index++) {
            PdfTextRun run = source[index];
            if (run.EndSpacing == 0D || run.Text.Length == 0) {
                result?.Add(run);
                continue;
            }
            result ??= new System.Collections.Generic.List<PdfTextRun>(source.Take(index));
            int last = run.Text.Length - 1;
            if (last > 0) result.Add(run.WithText(run.Text.Substring(0, last)).WithLayoutAnchor(PdfTextRun.KeepLayoutAnchorEdges(run.LayoutAnchor, start: true, end: false)));
            PdfTextRun end = run.WithText(run.Text.Substring(last)).WithEndSpacing(0D)
                .WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(run.CharacterSpacing.ToPoints() + run.EndSpacing))
                .WithLayoutAnchor(PdfTextRun.KeepLayoutAnchorEdges(run.LayoutAnchor, start: last == 0, end: true));
            end.LineBreakRules = (end.LineBreakRules ?? PdfTextLineBreakRules.Default).EndingWithGap;
            result.Add(end);
        }
        return result ?? source;
    }

    // A numbering label sizes its line from the numbering font, which a separate strut carries when it is not
    // the painted font. A glyph that a fallback font paints in its place adds no height of its own.
    // Without that strut the line holds the label's size in the font of the text beside it, as Word sizes it by the
    // font it paints the label with and not by the one that lacks the glyph.
    private static void AddFallbackLabelRuns(System.Collections.Generic.List<PdfTextRun> target,
        System.Collections.Generic.IReadOnlyList<PdfTextRun> source, int index, System.Collections.Generic.IReadOnlyList<PdfTextRun> painted) {
        foreach (PdfTextRun part in painted) {
            PdfTextRun copy = part.WithHorizontalOffset(part.HorizontalOffset);
            copy.ScriptLineBox = new PdfScriptLineBox(double.Epsilon, 0D);
            target.Add(copy);
        }
        PdfTextRun label = source[index], font = label;
        // The space between the label and the text is an inline box.
        for (int next = index + 1; next < source.Count; next++) {
            if (source[next] is { IsLineBoxStrut: true, ContributesLineBoxDescent: false }) return;
            if (source[next].InlineElement != null) continue;
            font = source[next];
            break;
        }
        target.Add(new PdfTextRun(string.Empty, bold: font.Bold, italic: font.Italic, fontSize: label.FontSize,
            standardFont: font.StandardFont, fontFamily: font.FontFamily) { IsLineBoxStrut = true, ContributesLineBoxDescent = false });
    }

    // Imported Word documents size and place superscript and subscript text from the font's OS/2
    // metrics: the script size is the font's script size rounded to half a point, and the offset
    // is the font's script offset rounded to half a point, limited to the line of the run's own size. The result is ordinary baseline text with an explicit size and shift.
    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> ApplyImportedScriptGeometry(
        System.Collections.Generic.IReadOnlyList<PdfTextRun> source, PdfStandardFont baseFont, PdfCreateOptions? options) {
        if (options?.UseFontUnitTextLayout != true) return source;
        System.Collections.Generic.List<PdfTextRun>? result = null;
        for (int index = 0; index < source.Count; index++) {
            PdfTextRun run = source[index];
            PdfTextRun mapped = run.Baseline != OfficeTextBaseline.Normal && run.InlineElement == null && run.FontSize.HasValue
                ? MapImportedScriptRun(run, baseFont, options) : run;
            if (result == null && !ReferenceEquals(mapped, run)) {
                result = new System.Collections.Generic.List<PdfTextRun>(source.Count);
                for (int prior = 0; prior < index; prior++) result.Add(source[prior]);
            }
            result?.Add(mapped);
        }
        return result ?? source;
    }

    // Layout normalizes the same runs many times. Resolving the font's script metrics is the costly
    // part, so each source run keeps its resolved geometry with the inputs it was computed from. The
    // copy itself is made on every call, so later changes to the source run always reach it.
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<PdfTextRun, ImportedScriptRunCache> ImportedScriptRuns = new();

    private sealed class ImportedScriptRunCache {
        internal volatile ImportedScriptGeometry? Value;
    }

    private sealed record ImportedScriptGeometry(PdfCreateOptions Options, PdfStandardFont BaseFont, double SourceSize,
        OfficeTextBaseline Baseline, string? FontFamily, PdfStandardFont? StandardFont, bool Bold, bool Italic,
        double? ScriptSize, double Offset);

    private static PdfTextRun MapImportedScriptRun(PdfTextRun run, PdfStandardFont baseFont, PdfCreateOptions options) {
        ImportedScriptRunCache cache = ImportedScriptRuns.GetValue(run, static _ => new ImportedScriptRunCache());
        double size = run.FontSize!.Value.ToPoints();
        ImportedScriptGeometry? geometry = cache.Value;
        if (geometry == null || !ReferenceEquals(geometry.Options, options) || geometry.BaseFont != baseFont ||
            geometry.SourceSize != size || geometry.Baseline != run.Baseline || geometry.FontFamily != run.FontFamily ||
            geometry.StandardFont != run.StandardFont || geometry.Bold != run.Bold || geometry.Italic != run.Italic) {
            double? scriptSize = null;
            double offset = 0D;
            if (ResolveImportedScriptMetric(run, baseFont, options) is { } metric) {
                bool superscript = run.Baseline == OfficeTextBaseline.Superscript;
                scriptSize = Math.Max(0.5D, RoundToHalfPoint(size * metric.SizeRatio));
                PdfNamedFontFace? named = options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace face) ? face : null;
                // Word for Mac does not follow the line of the font; its offsets end near these shares of the size.
                double limit = (options.UseHorizontalHeaderLineMetrics ? null
                    : ResolveFontLineMetrics(ResolveFontForRun(run, baseFont), named, options)?.GetScriptOffsetLimit(size, scriptSize.Value, superscript))
                    ?? size * (superscript ? 0.35D : 0.08D);
                double magnitude = RoundToHalfPoint(Math.Min(size * metric.OffsetRatio, limit));
                offset = superscript ? magnitude : -magnitude;
            }
            geometry = new ImportedScriptGeometry(options, baseFont, size, run.Baseline, run.FontFamily, run.StandardFont,
                run.Bold, run.Italic, scriptSize, offset);
            cache.Value = geometry;
        }
        return geometry.ScriptSize is { } resolvedSize ? run.WithScriptGeometry(resolvedSize, geometry.Offset) : run;
    }

    private static double RoundToHalfPoint(double value) => Math.Round(value * 2D, MidpointRounding.AwayFromZero) / 2D;

    private static OfficeIMO.Drawing.OfficeOpenTypeDecorationMetrics.ScriptMetric? ResolveImportedScriptMetric(PdfTextRun run,
        PdfStandardFont baseFont, PdfCreateOptions options) {
        PdfNamedFontFace? named = options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace face)
            ? face : null;
        OfficeIMO.Drawing.OfficeOpenTypeDecorationMetrics? metrics = ResolveFontDecorationMetrics(ResolveFontForRun(run, baseFont), named, options);
        bool superscript = run.Baseline == OfficeTextBaseline.Superscript;
        // Yu Gothic states no superscript offset, and MS Mincho one that starts at the top of the line. Word then sets both
        // scripts at 60%, raised by 40% or lowered by 20%.
        if (metrics?.Superscript is { } stated && (stated.OffsetRatio == 0D ||
            stated.OffsetRatio >= ResolveFontLineMetrics(ResolveFontForRun(run, baseFont), named, options)?.AscentRatio))
            return OfficeIMO.Drawing.OfficeOpenTypeDecorationMetrics.ScriptMetric.TryCreate(60, superscript ? 40 : 20, 100);
        return superscript ? metrics?.Superscript : metrics?.Subscript;
    }

    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> ApplyInheritedRunFontStyle(
        System.Collections.Generic.IReadOnlyList<PdfTextRun> source, PdfStandardFont baseFont) {
        PdfStandardFont normal = ChooseNormal(baseFont);
        bool bold = baseFont == ChooseBold(normal) || baseFont == ChooseBoldItalic(normal);
        bool italic = baseFont == ChooseItalic(normal) || baseFont == ChooseBoldItalic(normal);

        // Measurement, fallback, wrapping and resource usage consume the same
        // effective style. An explicit run font selects its own face; only runs
        // without that selection inherit the parent's bold/italic face.
        System.Collections.Generic.List<PdfTextRun>? styled = null;
        for (int index = 0; index < source.Count; index++) {
            PdfTextRun sourceRun = source[index];
            bool effectiveBold = bold;
            bool effectiveItalic = italic;
            if (sourceRun.StandardFont is PdfStandardFont selectedFont) {
                PdfStandardFont selectedNormal = ChooseNormal(selectedFont);
                effectiveBold = selectedFont == ChooseBold(selectedNormal) || selectedFont == ChooseBoldItalic(selectedNormal);
                effectiveItalic = selectedFont == ChooseItalic(selectedNormal) || selectedFont == ChooseBoldItalic(selectedNormal);
            }
            PdfTextRun run = sourceRun.WithInheritedFontStyle(effectiveBold, effectiveItalic);
            if (ReferenceEquals(run, source[index])) continue;
            styled ??= new System.Collections.Generic.List<PdfTextRun>(source);
            styled[index] = run;
        }
        return styled ?? source;
    }

    // Returns null when the run is kept as-is (no fallback needed); otherwise the expanded runs.
    // Mirrors the original branch order exactly so output is unchanged.
    private static System.Collections.Generic.IReadOnlyList<PdfTextRun>? ResolveRunFallbackExpansion(PdfTextRun run, PdfStandardFont baseFont, PdfCreateOptions? options,
        bool substituteUncovered = true) {
        if (run.InlineElement != null) {
            return null;
        }
        if (options != null && PdfCharacterFallback.TrySplit(run, options, baseFont) is { } simplerParts) {
            // The parts no longer hold characters that can be written more simply, so each resolves without splitting again.
            var expanded = new System.Collections.Generic.List<PdfTextRun>(simplerParts.Count);
            foreach (PdfTextRun part in simplerParts) {
                expanded.AddRange(ResolveRunFallbackExpansion(part, baseFont, options, substituteUncovered) ?? new[] { part });
            }
            return expanded;
        }
        // Only a run carrying a planned fallback can resolve to other runs.
        if (options != null && run.PlannedFontFallback != null) {
            System.Collections.Generic.IReadOnlyList<PdfTextRun> resolved = options.ResolvePlannedNamedFallbackRuns(run);
            if (resolved.Count != 1 || !ReferenceEquals(resolved[0], run)) return resolved;
        }

        bool preferSelectedCallerFamily =
            options?.ShouldPreferSelectedCallerFamily(run.FontFamily) == true;
        if (preferSelectedCallerFamily
            && CanWriteRunWithSelectedFont(run, baseFont, options)) {
            return null;
        }

        if (options?.TryGetEffectiveRenderingProfileFallbacks(
                run.FontFamily,
                run.Bold,
                run.Italic,
                out PdfEmbeddedFontFallbackSet? profileFamilyFallbacks) == true
            && profileFamilyFallbacks != null
            && ((preferSelectedCallerFamily
                 && TryPlanFallbackRunsPreservingSelectedFont(
                    run,
                    baseFont,
                    options,
                    profileFamilyFallbacks,
                    out System.Collections.Generic.IReadOnlyList<PdfTextRun> profileRuns))
                || TryPlanFallbackTextRuns(
                    profileFamilyFallbacks,
                    run.Text,
                    run,
                    options,
                    ResolveFontForRun(run, baseFont),
                    out profileRuns))) {
            return profileRuns;
        }

        if (CanWriteRunWithSelectedFont(run, baseFont, options)) {
            return null;
        }

        PdfEmbeddedFontFallbackSet? declaredFallbacks =
            options?.GetEffectiveRenderingProfileDeclaredFallbacks(
                run.Bold,
                run.Italic);
        bool keepSpaces = substituteUncovered && run.SourceText == null && (options?.SubstituteUncoveredText == true || options?.KeepUncoveredSpaces == true);
        substituteUncovered = keepSpaces && options!.SubstituteUncoveredText;
        // A space paints nothing, so a font that was only picked to cover characters does not change the height of its line.
        if (keepSpaces && declaredFallbacks == null && !options!.HasCallerFallbackFont &&
            ReplaceUncoveredRunText(run, baseFont, options, spacesOnly: true) is { } spaced) {
            return ResolveParts(spaced, substituteUncovered: true);
        }

        PdfEmbeddedFontFallbackSet? fallbackSet = declaredFallbacks ?? options?.EmbeddedFontFallbacksSnapshot;
        if (fallbackSet != null
            && (TryPlanFallbackRunsPreservingSelectedFont(run, baseFont, options, fallbackSet, out System.Collections.Generic.IReadOnlyList<PdfTextRun> plannedRuns)
                || TryPlanFallbackTextRuns(fallbackSet, run.Text, run, options, ResolveFontForRun(run, baseFont), out plannedRuns))) {
            return plannedRuns;
        }

        if (substituteUncovered && ReplaceUncoveredRunText(run, baseFont, options!, spacesOnly: false) is { } replaced) {
            return ResolveParts(replaced, substituteUncovered: false);
        }

        return null;

        System.Collections.Generic.List<PdfTextRun> ResolveParts(System.Collections.Generic.List<PdfTextRun> parts, bool substituteUncovered) {
            var resolved = new System.Collections.Generic.List<PdfTextRun>(parts.Count);
            foreach (PdfTextRun part in parts) {
                resolved.AddRange(ResolveRunFallbackExpansion(part, baseFont, options, substituteUncovered) ?? new[] { part });
            }
            return resolved;
        }
    }

    // Text elements that neither the run's font nor a fallback covers are painted as a simpler glyph or a
    // missing-glyph mark, as Word draws a box for a character no font has. Each becomes a run of its own that
    // keeps the source text for extraction, and is reported. A space has nothing to paint, so it only keeps its width
    // and is not a loss. With spacesOnly, only the spaces that the run's own font lacks are replaced. Returns null when
    // every element is covered.
    private static System.Collections.Generic.List<PdfTextRun>? ReplaceUncoveredRunText(PdfTextRun run, PdfStandardFont baseFont, PdfCreateOptions options,
        bool spacesOnly) {
        string text = run.Text ?? string.Empty;
        System.Collections.Generic.List<PdfTextRun>? runs = null;
        var replacements = new System.Collections.Generic.Dictionary<string, string?>(StringComparer.Ordinal);
        var uncoveredBlanks = new System.Collections.Generic.Dictionary<string, bool>(StringComparer.Ordinal);
        string? blankFamily = null;
        int covered = 0;
        int blankStart = -1;
        int position = 0;
        foreach (string element in OfficeIMO.Drawing.OfficeTextElements.Enumerate(text)) {
            int start = position;
            position += element.Length;
            if (IsUncoveredBlank(element)) {
                if (blankStart < 0) blankStart = start;
                continue;
            }
            AddBlanks(start);
            if (spacesOnly || element.All(IsFallbackLayoutSeparator)) continue;
            if (!replacements.TryGetValue(element, out string? replacement)) {
                replacement = IsCovered(element) ? null : PdfUncoveredText.ChooseReplacement(element, IsCovered);
                replacements.Add(element, replacement);
                if (replacement != null) {
                    options.AddLayoutDiagnostic(OfficeDiagnosticCodes.TextGlyphReplaced, "text",
                        PdfUncoveredText.DescribeReplacement(element), PdfLayoutDiagnosticKind.SimplifiedContent);
                }
            }
            if (replacement == null) continue;
            runs ??= new System.Collections.Generic.List<PdfTextRun>();
            if (start > covered) runs.Add(run.WithText(text.Substring(covered, start - covered)));
            covered = position;
            // A compatibility form can have several characters; the first carries the source text for all of them.
            string source = element;
            foreach (string painted in OfficeIMO.Drawing.OfficeTextElements.Enumerate(replacement)) {
                runs.Add(run.WithReplacedText(painted, source));
                source = string.Empty;
            }
        }
        AddBlanks(position);
        if (runs == null) return null;
        if (covered < text.Length) runs.Add(run.WithText(text.Substring(covered)));
        PdfTextFallbackPlan.KeepHorizontalOffsetOnFirstGeneratedRun(runs);
        return runs;

        // A blank whose font cannot be registered is handled as any other uncovered character.
        bool IsUncoveredBlank(string element) {
            if (!PdfBlankSpaceFont.IsBlankSpace(element)) return false;
            if (!uncoveredBlanks.TryGetValue(element, out bool uncovered)) {
                uncovered = spacesOnly ? !CanWriteRunWithSelectedFont(run.WithText(element), baseFont, options) : !IsCovered(element);
                if (uncovered && blankFamily == null) {
                    uncovered = options.TryResolvePlannedNamedFallback(ResolveBlankSpaceFont(run, baseFont, options), out string familyName);
                    if (uncovered) blankFamily = familyName;
                }
                uncoveredBlanks.Add(element, uncovered);
            }
            return uncovered;
        }

        // Neighbouring spaces share one run.
        void AddBlanks(int end) {
            if (blankStart < 0) return;
            runs ??= new System.Collections.Generic.List<PdfTextRun>();
            if (blankStart > covered) runs.Add(run.WithText(text.Substring(covered, blankStart - covered)));
            runs.Add(run.WithText(text.Substring(blankStart, end - blankStart)).WithResolvedFallbackFontFamily(blankFamily!));
            covered = end;
            blankStart = -1;
        }

        // Covered means the run's font writes the text, or the fallbacks expand it into runs that can be written,
        // which also requires a free font resource for a slot-based fallback.
        bool IsCovered(string value) {
            PdfTextRun probe = run.WithText(value);
            return CanWriteRunWithSelectedFont(probe, baseFont, options)
                || ResolveRunFallbackExpansion(probe, baseFont, options, substituteUncovered: false) is { } parts
                && parts.All(part => part.InlineElement != null || CanWriteRunWithSelectedFont(part, baseFont, options, allowLayoutControls: true));
        }
    }

    // The blank companion of the font that would have painted the run, so the line keeps that font's height.
    private static PdfEmbeddedFontFallbackCandidate ResolveBlankSpaceFont(PdfTextRun run, PdfStandardFont baseFont, PdfCreateOptions options) {
        if (options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace face)) {
            bool fallback = options.IsAutomaticFallbackFamily(face.FamilyKey);
            if (options.TryGetNamedFontProgram(face, out PdfTrueTypeFontProgram? named) && named != null) return PdfBlankSpaceFont.For(named, fallback);
            if (options.TryGetNamedOpenTypeCffFontProgram(face, out PdfOpenTypeCffFontProgram? namedCff) && namedCff != null) return PdfBlankSpaceFont.For(namedCff, fallback);
        }
        PdfStandardFont font = ResolveFontForRun(run, baseFont);
        if (options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? embedded) && embedded != null) return PdfBlankSpaceFont.For(embedded, options.IsAutomaticFallbackFamily(font));
        if (options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out PdfOpenTypeCffFontProgram? cff) && cff != null) return PdfBlankSpaceFont.For(cff, isAutomaticFallback: false);
        return PdfBlankSpaceFont.For(font, (int)Math.Round(GetAscender(font, 1000D)), (int)Math.Round(GetDescender(font, 1000D)));
    }

    private static bool TryPlanFallbackRunsPreservingSelectedFont(
        PdfTextRun run,
        PdfStandardFont baseFont,
        PdfCreateOptions? options,
        PdfEmbeddedFontFallbackSet fallbackSet,
        out System.Collections.Generic.IReadOnlyList<PdfTextRun> plannedRuns) {
        plannedRuns = Array.Empty<PdfTextRun>();
        string text = run.Text ?? string.Empty;
        if (text.Length == 0 || IsLayoutControlRun(run)) {
            plannedRuns = new[] { run };
            return true;
        }

        PdfStandardFont fontForRun = ResolveFontForRun(run, baseFont);
        var runs = new System.Collections.Generic.List<PdfTextRun>();

        for (int index = 0; index < text.Length;) {
            char ch = text[index];
            if (IsFallbackLayoutSeparator(ch)) {
                if (ch == '\t') {
                    runs.Add(PdfTextRun.Tab(run.TabLeader, run.TabAlignment));
                } else {
                    runs.Add(PdfTextRun.LineBreak());
                    if (ch == '\r' && index + 1 < text.Length && text[index + 1] == '\n') {
                        index++;
                    }
                }

                index++;
                continue;
            }

            int segmentStart = index;
            bool selectedFontCanWrite = TryGetSelectedFontCoveredFallbackTextLength(text, index, run, fontForRun, options, out int coveredLength);
            index += coveredLength;
            while (index < text.Length &&
                   !IsFallbackLayoutSeparator(text[index]) &&
                   selectedFontCanWrite == TryGetSelectedFontCoveredFallbackTextLength(text, index, run, fontForRun, options, out coveredLength)) {
                index += coveredLength;
            }

            string segment = text.Substring(segmentStart, index - segmentStart);
            if (selectedFontCanWrite) {
                runs.Add(CreateStyledTextRun(segment, run, run.StandardFont));
                continue;
            }

            if (!TryPlanFallbackTextRuns(fallbackSet, segment, run, options, fontForRun, out System.Collections.Generic.IReadOnlyList<PdfTextRun> fallbackRuns)) {
                plannedRuns = Array.Empty<PdfTextRun>();
                return false;
            }

            runs.AddRange(fallbackRuns);
        }

        PdfTextFallbackPlan.KeepHorizontalOffsetOnFirstGeneratedRun(runs);
        plannedRuns = runs.AsReadOnly();
        return true;
    }

    private static bool TryPlanFallbackTextRuns(
        PdfEmbeddedFontFallbackSet fallbackSet,
        string? text,
        PdfTextRun styleTemplate,
        PdfCreateOptions? options,
        PdfStandardFont selectedFont,
        out System.Collections.Generic.IReadOnlyList<PdfTextRun> plannedRuns) {
        plannedRuns = Array.Empty<PdfTextRun>();
        string value = text ?? string.Empty;
        PdfTextFallbackPlan plan = fallbackSet.PlanText(
            value,
            shapingMode: options?.TextShapingModeSnapshot ?? PdfTextShapingMode.UnicodeScalar);
        if (!plan.IsFullyCovered ||
            options == null) {
            return false;
        }

        if (fallbackSet.UsesNamedFontFamilies) {
            plannedRuns = fallbackSet.CreateNamedTextRuns(plan, styleTemplate)
                .Select(options.ResolvePlannedNamedFallbackRun).ToArray();
            return PlannedRunsCanBeWritten(ref plannedRuns, selectedFont, options);
        }

        if (!TryResolveFallbackFontSlots(fallbackSet, plan, selectedFont, options, out System.Collections.Generic.IReadOnlyDictionary<int, PdfStandardFont> fontSlots)) {
            return false;
        }

        fallbackSet.RegisterFonts(options, fontSlots);
        foreach (PdfStandardFont slot in fontSlots.Values) {
            options.MarkEmbeddedFallbackFontFamilySlotUsed(slot);
        }

        plannedRuns = plan.ToTextRuns(fontSlots, styleTemplate).Select(options.ResolvePlannedNamedFallbackRun).ToArray();
        return PlannedRunsCanBeWritten(ref plannedRuns, selectedFont, options);
    }

    // A styled run's regular-face companion needs a named family. When none can be registered,
    // the plan is not renderable and the text falls back to the ordinary missing-glyph handling.
    // The same holds for white space: a plan leaves out the spaces its fonts lack without a finding, and
    // the document font that then writes them can lack them too.
    private static bool PlannedRunsCanBeWritten(ref System.Collections.Generic.IReadOnlyList<PdfTextRun> plannedRuns,
        PdfStandardFont selectedFont, PdfCreateOptions options) {
        if (!plannedRuns.Any(run => run.PlannedFontFallback?.IsRegularFaceCandidate == true ||
                run.InlineElement == null && string.IsNullOrWhiteSpace(run.Text) &&
                !CanWriteRunWithSelectedFont(run, selectedFont, options, allowLayoutControls: true))) return true;
        plannedRuns = Array.Empty<PdfTextRun>();
        return false;
    }

    private static bool TryResolveFallbackFontSlots(
        PdfEmbeddedFontFallbackSet fallbackSet,
        PdfTextFallbackPlan plan,
        PdfStandardFont selectedFont,
        PdfCreateOptions? options,
        out System.Collections.Generic.IReadOnlyDictionary<int, PdfStandardFont> fontSlots) {
        PdfStandardFont selectedFamily = PdfStandardFontMapper.GetFontFamily(selectedFont);
        var resolved = new System.Collections.Generic.Dictionary<int, PdfStandardFont>();
        var used = new System.Collections.Generic.HashSet<PdfStandardFont>();
        var reservedDocumentSlots = CreateReservedDocumentFontSlots(options);
        var plannedCandidateIndexes = new System.Collections.Generic.HashSet<int>(plan.Segments
            .Select(segment => segment.FontIndex)
            .Where(index => index >= 0 && index < fallbackSet.Candidates.Count)
            .Distinct());

        foreach (int index in plannedCandidateIndexes.OrderBy(index => index)) {
            PdfEmbeddedFontFallbackCandidate candidate = fallbackSet.Candidates[index];
            PdfStandardFont requested = PdfStandardFontMapper.GetFontFamily(fallbackSet.FontSlots[index]);
            if (CanUseFallbackFontSlot(requested, candidate, fallbackSet, plannedCandidateIndexes, selectedFamily, used, reservedDocumentSlots, options)) {
                resolved[index] = requested;
                used.Add(requested);
                continue;
            }

            PdfStandardFont? replacement = null;
            foreach (PdfStandardFont family in FallbackFontSlotFamilies) {
                if (CanUseFallbackFontSlot(family, candidate, fallbackSet, plannedCandidateIndexes, selectedFamily, used, reservedDocumentSlots, options)) {
                    replacement = family;
                    break;
                }
            }

            if (!replacement.HasValue) {
                fontSlots = new System.Collections.Generic.Dictionary<int, PdfStandardFont>();
                return false;
            }

            resolved[index] = replacement.Value;
            used.Add(replacement.Value);
        }

        fontSlots = resolved;
        return true;
    }

    private static bool CanUseFallbackFontSlot(
        PdfStandardFont family,
        PdfEmbeddedFontFallbackCandidate candidate,
        PdfEmbeddedFontFallbackSet fallbackSet,
        System.Collections.Generic.HashSet<int> plannedCandidateIndexes,
        PdfStandardFont selectedFamily,
        System.Collections.Generic.HashSet<PdfStandardFont> used,
        System.Collections.Generic.HashSet<PdfStandardFont> reservedDocumentSlots,
        PdfCreateOptions? options) {
        PdfStandardFont normalized = PdfStandardFontMapper.GetFontFamily(family);
        return normalized != selectedFamily &&
               !used.Contains(normalized) &&
               !reservedDocumentSlots.Contains(normalized) &&
               FontFamilySlotIsEmptyOrCandidate(normalized, candidate, fallbackSet, plannedCandidateIndexes, options);
    }

    private static System.Collections.Generic.HashSet<PdfStandardFont> CreateReservedDocumentFontSlots(PdfCreateOptions? options) {
        var reserved = new System.Collections.Generic.HashSet<PdfStandardFont>();
        if (options == null) {
            return reserved;
        }

        PdfCreateOptions.AddRegisteredFontFamilySlot(reserved, options.DefaultFont);
        PdfCreateOptions.AddRegisteredFontFamilySlot(reserved, options.HeaderFont);
        PdfCreateOptions.AddRegisteredFontFamilySlot(reserved, options.FooterFont);
        return reserved;
    }

    internal static bool IsFallbackLayoutSeparator(char ch) =>
        ch == '\n' || ch == '\r' || ch == '\t';

    private static bool TryGetSelectedFontCoveredFallbackTextLength(string text, int index, PdfTextRun run, PdfStandardFont fontForRun, PdfCreateOptions? options, out int length) {
        if (IsOptionalBreak(text[index])) {
            length = 1;
            return true;
        }
        string textElement = OfficeIMO.Drawing.OfficeTextElements.NextTextElement(text, index);
        length = textElement.Length;
        if (options != null &&
            options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace namedFace)) {
            if (options.TryGetNamedFontProgram(namedFace, out PdfTrueTypeFontProgram? namedFontProgram) &&
                namedFontProgram != null) {
                return CanWriteWithEmbeddedFont(
                    textElement,
                    namedFontProgram,
                    options.TextShapingModeFor(text),
                    CreateSelectedManagedCoverageOptions(options, namedFontProgram.FontName, run,
                        options.ShouldPreferSelectedCallerFamily(run.FontFamily)));
            }

            if (options.TryGetNamedOpenTypeCffFontProgram(namedFace, out PdfOpenTypeCffFontProgram? namedCffFontProgram) &&
                namedCffFontProgram != null) {
                return CanWriteWithEmbeddedFont(
                    textElement,
                    namedCffFontProgram,
                    options.TextShapingModeFor(text),
                    CreateSelectedManagedCoverageOptions(options, namedCffFontProgram.FontName, run,
                        options.ShouldPreferSelectedCallerFamily(run.FontFamily)));
            }
        }

        if (options != null &&
            options.TryGetEmbeddedStandardFontProgram(fontForRun, out PdfTrueTypeFontProgram? fontProgram) &&
            fontProgram != null) {
            return CanWriteWithEmbeddedFont(
                textElement,
                fontProgram,
                options.TextShapingModeFor(text),
                CreateSelectedManagedCoverageOptions(options, fontProgram.FontName, run,
                    options.HasCallerOwnedEmbeddedFontFamily(fontForRun)));
        }

        if (options != null &&
            options.TryGetEmbeddedStandardOpenTypeCffFontProgram(fontForRun, out PdfOpenTypeCffFontProgram? cffFontProgram) &&
            cffFontProgram != null) {
            return CanWriteWithEmbeddedFont(
                textElement,
                cffFontProgram,
                options.TextShapingModeFor(text),
                CreateSelectedManagedCoverageOptions(options, cffFontProgram.FontName, run,
                    options.HasCallerOwnedEmbeddedFontFamily(fontForRun)));
        }

        return CanWriteTextWithSelectedFont(textElement, fontForRun, options, run);
    }

    private static bool FontFamilySlotIsEmptyOrCandidate(
        PdfStandardFont family,
        PdfEmbeddedFontFallbackCandidate candidate,
        PdfEmbeddedFontFallbackSet fallbackSet,
        System.Collections.Generic.HashSet<int> plannedCandidateIndexes,
        PdfCreateOptions? options) {
        if (options == null) {
            return true;
        }

        if (options.HasCallerOwnedEmbeddedFontFamily(family)) return false;
        if (options.IsEmbeddedFallbackFontFamilySlotUsed(family))
            return options.IsRegisteredFallbackFontFamily(family, candidate);

        PdfStandardFont normalized = PdfStandardFontMapper.GetFontFamily(family);
        for (int style = 0; style < 4; style++) {
            bool bold = (style & 1) != 0, italic = (style & 2) != 0;
            if (options.TryGetEmbeddedStandardFont(PdfStandardFontMapper.GetStyledFont(normalized, bold, italic), out PdfEmbeddedFont? embeddedFont) &&
                embeddedFont != null &&
                !embeddedFont.DataSnapshot.SequenceEqual(candidate.GetSlotFace(bold, italic).Data) &&
                !EmbeddedFontMatchesUnusedFallbackCandidate(embeddedFont, bold, italic, fallbackSet, plannedCandidateIndexes)) {
                return false;
            }
        }

        return true;
    }

    private static bool EmbeddedFontMatchesUnusedFallbackCandidate(
        PdfEmbeddedFont embeddedFont,
        bool bold,
        bool italic,
        PdfEmbeddedFontFallbackSet fallbackSet,
        System.Collections.Generic.HashSet<int> plannedCandidateIndexes) {
        byte[] embeddedData = embeddedFont.DataSnapshot;
        for (int index = 0; index < fallbackSet.Candidates.Count; index++) {
            if (!plannedCandidateIndexes.Contains(index) &&
                embeddedData.SequenceEqual(fallbackSet.Candidates[index].GetSlotFace(bold, italic).Data)) {
                return true;
            }
        }

        return false;
    }
}
