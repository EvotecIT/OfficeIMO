using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Uses shared cluster/visual ownership for generic and imported Word character spacing. Segments before
    /// <paramref name="firstSegment"/> keep their advances. With <paramref name="hangsWideSpaces"/> the wide spaces that end the
    /// line stand past its edge, so the character before them is its last.
    /// </summary>
    private static RichLineJustification PlanRichCharacterDistribution(List<RichSeg> segments,
        double naturalWidth, double availableWidth, PdfCreateOptions options, bool useWordJustificationSpacing, int firstSegment = 0, bool eastAsian = false,
        bool hangsWideSpaces = false) {
        var text = new StringBuilder();
        var indexes = new List<int>();
        var owners = new List<(int Segment, int Glyph)>();
        var commands = new PdfTextShowCommand?[segments.Count];
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            if (segment.LeadingSpace && !segment.LeadingIsTab) {
                for (int space = 0; space < segment.LeadingSpaceCount; space++) {
                    indexes.Add(text.Length);
                    owners.Add((index, -1));
                    text.Append(' ');
                }
            }
            if (segment.InlineElement != null) {
                indexes.Add(text.Length);
                owners.Add((index, -2));
                text.Append('\uFFFC');
                continue;
            }
            if (segment.Text.Length == 0) continue;
            PdfTextShowCommand ownership = segment.KerningCommand is { VisualGlyphs: not null } prepared ? prepared :
                EncodeTextShowCommand(segment.Text, segment.Font, segment.NamedFont, options,
                    segment.FeatureSettings, segment.TextDirection, segment.FontMetricScale,
                    segment.HorizontalTextScaling, segment.PreservesPaintedGlyphs, requireGlyphClusters: true);
            PdfTextShowCommand command = segment.KerningCommand ?? ownership;
            if (command.GlyphCount != ownership.GlyphCount || command.GlyphHex != ownership.GlyphHex)
                throw new InvalidOperationException("Character distribution must retain the prepared encoded glyphs.");
            commands[index] = command;
            int start = text.Length;
            // Encoded glyph ownership is relative to painted text, without optional breaks.
            string paintedText = WithoutOptionalBreaks(segment.Text);
            text.Append(paintedText);
            if (ownership.VisualGlyphs is { } glyphs) {
                int[] sourceIndexes = ResolveRichGlyphClusterStarts(glyphs);
                for (int glyph = 0; glyph < glyphs.Count; glyph++) {
                    indexes.Add(start + sourceIndexes[glyph]);
                    owners.Add((index, glyph));
                }
            } else {
                // The only cluster-free encoding here is a standard one-byte WinAnsi font.
                // Embedded encoders were explicitly requested to return shaped ownership.
                if (command.GlyphCount != paintedText.Length)
                    throw new InvalidOperationException("Character distribution requires encoded glyph source ownership.");
                for (int glyph = 0; glyph < command.GlyphCount; glyph++) {
                    indexes.Add(start + glyph);
                    owners.Add((index, glyph));
                }
            }
        }
        if (indexes.Count < 2) return new RichLineJustification(segments, 0D, naturalWidth, alignCenter: useWordJustificationSpacing);
        bool[] boundaries = OfficeOpenTypeTracking.GetBoundaries(text.ToString(), indexes);
        // Source-only controls can follow the final visible cluster. Character
        // distribution expands between visible clusters, never after the last.
        int final = boundaries.Length - 1;
        for (int index = final; index >= 0; index--) {
            if (!boundaries[index]) continue;
            boundaries[index] = false;
            final = index;
            if (!hangsWideSpaces || owners[index].Glyph < 0 || !PdfTextLineBreakRules.IsWideSpace(text[indexes[index]])) break;
        }
        for (int index = 0; index < boundaries.Length && (owners[index].Segment < firstSegment ||
            eastAsian && owners[index] == (firstSegment, -1)); index++) boundaries[index] = false;
        if (eastAsian) return PlanEastAsianDistribution(segments, naturalWidth, availableWidth, text.ToString(), indexes, boundaries, final, owners, commands, options);
        int opportunities = boundaries.Count(boundary => boundary);
        if (opportunities == 0) return new RichLineJustification(segments, 0D, naturalWidth, alignCenter: useWordJustificationSpacing);
        if (useWordJustificationSpacing)
            return PlanRichWordCharacterDistribution(segments, naturalWidth, availableWidth, options,
                boundaries, owners, commands, opportunities);
        double spacing = (availableWidth - naturalWidth) / opportunities;
        var leading = new int[segments.Count];
        var inline = new int[segments.Count];
        var glyphBoundaries = new bool[segments.Count][];
        for (int boundary = 0; boundary < boundaries.Length; boundary++) {
            if (!boundaries[boundary]) continue;
            (int segment, int glyph) = owners[boundary];
            if (glyph == -1) leading[segment]++;
            else if (glyph == -2) inline[segment]++;
            else {
                glyphBoundaries[segment] ??= new bool[commands[segment]!.GlyphCount];
                glyphBoundaries[segment][glyph] = true;
            }
        }
        var distributed = new List<RichSeg>(segments.Count);
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            bool[]? selected = glyphBoundaries[index];
            int count = (selected?.Count(boundary => boundary) ?? 0) + inline[index];
            distributed.Add(count == 0 && leading[index] == 0 ? segment : segment.WithJustification(
                count * spacing, segment.LeadingAdvance + leading[index] * spacing,
                selected == null ? null : commands[index]!.WithJustificationAdvances(Array.ConvertAll(selected, boundary => boundary ? spacing : 0D))));
        }
        return new RichLineJustification(distributed, 0D, availableWidth);
    }

    /// <summary>Consumes ordinary-space capacity, then source-average capacity, before equal residual expansion.</summary>
    private static RichLineJustification PlanRichWordCharacterDistribution(List<RichSeg> segments,
        double naturalWidth, double availableWidth, PdfCreateOptions options, bool[] boundaries,
        List<(int Segment, int Glyph)> owners, PdfTextShowCommand?[] commands, int opportunities) {
        double adjustment = availableWidth - naturalWidth;
        var preferredCharacters = new double?[segments.Count];
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            if (segment.InlineElement == null && segment.Text.Length > 0)
                preferredCharacters[index] = GetWordPreferredCharacterCapacity(segment, options);
        }

        var resources = new List<OfficeTextSpacingResource>();
        for (int boundary = 0; boundary < boundaries.Length; boundary++) {
            if (!boundaries[boundary]) continue;
            (int index, int glyph) = owners[boundary];
            RichSeg segment = segments[index];
            if (glyph == -1 && IsWordExpansionSpace(segment)) {
                // A preserved group retains one opportunity per source space.
                // Its aggregate source advance supplies their preferred shares.
                double spaceCapacity = Math.Max(0D, segment.LeadingAdvance / segment.LeadingSpaceCount / 2D);
                resources.Add(new OfficeTextSpacingResource(boundary, 0, 0D, spaceCapacity));
            } else if (glyph >= 0 && preferredCharacters[index] is double characterCapacity) {
                resources.Add(new OfficeTextSpacingResource(boundary, 2, 0D, characterCapacity));
            }
            // Objects and unavailable source metrics retain their existing
            // boundary opportunity without inventing a preferred font average.
            resources.Add(new OfficeTextSpacingResource(boundary, 4, 0D, adjustment / opportunities));
        }
        return ApplyCharacterAllocation(segments, naturalWidth, resources, adjustment, owners, commands);
    }

    /// <summary>
    /// Stretches a line of East Asian text as Word does: each space grows by half of its width, then the space between East
    /// Asian and Latin text up to half of the character size, and the East Asian characters share the rest. A narrower line
    /// takes its width from the punctuation marks and then from the space around Latin text.
    /// </summary>
    private static RichLineJustification PlanEastAsianDistribution(List<RichSeg> segments, double naturalWidth, double availableWidth,
        string text, List<int> indexes, bool[] boundaries, int final, List<(int Segment, int Glyph)> owners, PdfTextShowCommand?[] commands,
        PdfCreateOptions options) {
        double adjustment = availableWidth - naturalWidth;
        var resources = new List<OfficeTextSpacingResource>();
        var characters = new List<int>();
        // The Word 2010 and earlier layouts widen a space up to the average character width of its font.
        bool older = segments.Any(segment => segment.LineBreakRules?.Punctuation.HasFlag(PdfPunctuationFit.AnyAlignment) == true);
        for (int boundary = 0; boundary < boundaries.Length; boundary++) {
            if (!boundaries[boundary] && !(adjustment < 0D && boundary == final)) continue;
            (int index, int glyph) = owners[boundary];
            RichSeg segment = segments[index];
            char character = text[indexes[boundary]], next = boundary + 1 < indexes.Count ? text[indexes[boundary + 1]] : ' ';
            if (adjustment < 0D) {
                // A closing mark gives up its own empty half, an opening one the half in front of it. The gaps follow, and the
                // mark at the end of the line comes last.
                if (glyph < 0) continue;
                if (EndsWithAutomaticGap(segment, character, next)) resources.Add(new OfficeTextSpacingResource(boundary, 1, AutomaticGap(segment) / 2D, 0D));
                if (PauseAndClosingMarks.Contains(character) && Permits(segment, PdfPunctuationFit.Compresses) && !Permits(segment, PdfPunctuationFit.Narrowed)) resources.Add(new OfficeTextSpacingResource(boundary, boundary == final ? 2 : 0, MarkCompression(segment), 0D));
                if (OpeningMarks.Contains(next) && !IsClosedUpOpeningMark(segment) && Permits(segments[owners[boundary + 1].Segment], PdfPunctuationFit.Compresses))
                    resources.Add(new OfficeTextSpacingResource(boundary, 0, MarkCompression(segments[owners[boundary + 1].Segment]), 0D));
                continue;
            }
            if (glyph == -1 && IsWideCharacterSpace(segment)) characters.Add(boundary);
            else if (glyph == -1) {
                double space = segment.LeadingAdvance / segment.LeadingSpaceCount;
                if (IsWordExpansionSpace(segment)) resources.Add(new OfficeTextSpacingResource(boundary, 0, 0D, Math.Max(0D,
                    older ? (AverageCharacterWidth(segment, options) ?? space) - space : space / 2D)));
            } else if (EndsWithAutomaticGap(segment, character, next)) {
                resources.Add(new OfficeTextSpacingResource(boundary, 1, 0D, AutomaticGap(segment)));
            } else if (glyph >= 0 && IsEastAsianText(character)) characters.Add(boundary);
        }
        // Without a character left to stretch, the spaces share the rest, however wide they get.
        if (adjustment > 0D && characters.Count == 0) characters.AddRange(Enumerable.Range(0, boundaries.Length)
            .Where(boundary => boundaries[boundary] && owners[boundary].Glyph == -1 && IsWordExpansionSpace(segments[owners[boundary].Segment])));
        foreach (int boundary in characters) resources.Add(new OfficeTextSpacingResource(boundary, 4, 0D, adjustment / characters.Count));
        return ApplyCharacterAllocation(segments, naturalWidth, resources, adjustment, owners, commands);
    }

    private static RichLineJustification ApplyCharacterAllocation(List<RichSeg> segments, double naturalWidth, List<OfficeTextSpacingResource> resources,
        double adjustment, List<(int Segment, int Glyph)> owners, PdfTextShowCommand?[] commands) {
        OfficeTextSpacingAllocation allocation = OfficeTextSpacingAllocator.Allocate(owners.Count, resources, adjustment);
        var leading = new double[segments.Count];
        var glyphTotals = new double[segments.Count];
        var glyphAdvances = new double[segments.Count][];
        for (int boundary = 0; boundary < owners.Count; boundary++) {
            double delta = allocation.Deltas[boundary];
            if (delta == 0D) continue;
            (int index, int glyph) = owners[boundary];
            if (glyph == -1) leading[index] += delta;
            else {
                glyphTotals[index] += delta;
                if (glyph < 0) continue;
                glyphAdvances[index] ??= new double[commands[index]!.GlyphCount];
                glyphAdvances[index][glyph] += delta;
            }
        }
        var distributed = new List<RichSeg>(segments.Count);
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            double[]? advances = glyphAdvances[index];
            distributed.Add(glyphTotals[index] == 0D && leading[index] == 0D ? segment : segment.WithJustification(
                glyphTotals[index], segment.LeadingAdvance + leading[index],
                advances == null ? null : commands[index]!.WithJustificationAdvances(advances)));
        }
        return new RichLineJustification(distributed, 0D, naturalWidth + allocation.AppliedAdjustment);
    }

    /// <summary>Reads the resolved source face's optional average at the segment's effective page size.</summary>
    private static double? GetWordPreferredCharacterCapacity(RichSeg segment, PdfCreateOptions options) => AverageCharacterWidth(segment, options) / 32D;

    private static double? AverageCharacterWidth(RichSeg segment, PdfCreateOptions options) =>
        AverageCharacterWidth(segment.Font, segment.NamedFont, segment.FontSize, segment.Baseline, segment.HorizontalTextScaling, options);

    private static double? AverageCharacterWidth(PdfStandardFont font, PdfNamedFontFace? namedFont, double fontSize, OfficeTextBaseline baseline,
        double horizontalTextScaling, PdfCreateOptions options) {
        OfficeOpenTypeAverageAdvanceMetrics? average = null;
        if (namedFont is PdfNamedFontFace named) {
            if (options.TryGetNamedFontProgram(named, out PdfTrueTypeFontProgram? trueType) && trueType != null)
                average = trueType.AverageAdvanceMetrics;
            else if (options.TryGetNamedOpenTypeCffFontProgram(named, out PdfOpenTypeCffFontProgram? cff) && cff != null)
                average = cff.AverageAdvanceMetrics;
        } else {
            if (options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? trueType) && trueType != null)
                average = trueType.AverageAdvanceMetrics;
            else if (options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out PdfOpenTypeCffFontProgram? cff) && cff != null)
                average = cff.AverageAdvanceMetrics;
        }
        if (average is not OfficeOpenTypeAverageAdvanceMetrics metric) return null;
        // Keep the source metric continuous in points. Authored tracking and
        // character spacing belong to natural advances; PDF Tf/width rounding
        // does not redefine this optional resource.
        return metric.AverageAdvance / (double)metric.UnitsPerEm
            * EffectiveRichFontSize(fontSize, baseline)
            * (horizontalTextScaling / 100D);
    }
}
