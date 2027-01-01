using System.Runtime.CompilerServices;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeManagedTextShapingProvider {
    private static readonly ConditionalWeakTable<object, TypographyFont> TypographyFonts = new();

    // This path keeps nominal glyphs in logical order until the font has completed its
    // substitutions and attachments. Reversing scalars first loses ligature components.
    private OfficeTextShapingResult? ShapeTypography(OfficeTextShapingRequest request, out bool fontDirected, bool cacheProfile = false) {
        fontDirected = false;
        request.CancellationToken.ThrowIfCancellationRequested();
        if (request.Direction == OfficeTextDirection.TopToBottom || request.Text.Length == 0 ||
            request.Text.Length > MaximumNormalizationInput) return null;
        bool profileRequest = cacheProfile;
        if (!profileRequest && !OfficeArabicTextShaper.CanShapeAllJoiningCharacters(request.Text)) return null;
        try {
            object key = request.FontProgramCacheKeyForShaping ?? request.FontDataForShaping;
            TypographyFont cached = TypographyFonts.GetValue(key, _ => new TypographyFont(request));
            fontDirected = !profileRequest && cached.Substitution != null && OfficeTextElements.ContainsJoiningScript(request.Text);
            IOfficeFontProgram? font = cached.Font;
            OfficeOpenTypeReader? reader = cached.Reader;
            if (font == null || reader == null) return null;
            // A variable font shapes here only when its layout does not vary: GSUB without
            // feature variations and no GPOS, whose anchors and adjustments can carry deltas.
            // Advances stay nominal, so the consuming instance owns HVAR and phantom points.
            bool variable = reader.TryGetTable("fvar", out _, out _);
            if (!variable && request.VariationCoordinatesForShaping.Count != 0) return null;
            if (variable && !cached.HasInvariantLayout) return null;
            // Width measurement and painting often shape the same words against one immutable
            // font instance. Retain only successful short runs for static TrueType instances.
            cacheProfile &= !variable && request.FontProgramCacheKeyForShaping is OfficeTrueTypeFont &&
                request.Text.Length <= 128 && (request.Language?.Length ?? 0) <= 64;
            ProfileRunKey profileKey = default;
            if (cacheProfile) {
                profileKey = new ProfileRunKey(request.Text, request.UnitsPerEm, request.Direction, request.Language,
                    request.FeatureSettings, request.ResolvedDirectionalRun, request.ApplyDefaultLatinLigatures);
                if (cached.TryGetProfileRun(profileKey, out OfficeTextShapingResult? previous)) return previous;
            }
            if (profileRequest && !OfficeArabicTextShaper.CanShapeAllJoiningCharacters(request.Text)) return null;
            int[] scalars = OfficeUnicodeBidi.ToScalars(request.Text, out int[] starts);
            bool indic = false, southeastAsian = false, mainlandSyllables = false;
            foreach (int scalar in scalars) {
                if (OfficeIndicProfiles.IsIndic(scalar)) indic = true;
                else if (OfficeSoutheastAsianProfiles.ScriptTag(scalar) is string script) {
                    southeastAsian = true;
                    mainlandSyllables |= OfficeSoutheastAsianProfiles.IsMainlandSyllableTag(script);
                }
                else if (OfficeTextElements.IsShapingRequiredScriptScalar(scalar)) return null;
            }
            bool combinedPositioning = indic || southeastAsian;
            if (combinedPositioning && (variable || font is not OfficeTrueTypeFont || cached.Substitution == null)) return null;
            byte[] levels = ResolveTypographyLevels(request, scalars, out int paragraphLevel);
            if (!TryMapTypographyTokens(request, font, reader, scalars, starts, levels,
                out List<OfficeOpenTypeSubstitution.GlyphToken> tokens, usePinnedGraphemes: combinedPositioning)) return null;
            if (tokens.Count == 0 || cached.Substitution != null && HasReversedLatinTypography(tokens, starts, levels, request)) return null;
            if (!ApplyTypographySubstitutions(cached.Substitution, font, tokens, request, starts, levels)) return null;
            MergeLigatureClusters(tokens, request.CancellationToken);
            if (!HideTypographyControls(request, font, reader, tokens)) return null;
            if (!OfficeOpenTypeMarkPositioning.TryGetAttachments(request.FontDataForShaping, tokens,
                request.Language, request.FeatureSettings, request.CancellationToken, out OfficeOpenTypeMarkAttachment[] attachments,
                out bool marksInOrder, positionIndicInLookupOrder: combinedPositioning, cached.Reader, cached.GlyphFilter)) return null;
            if (marksInOrder && variable) return null;
            bool enclosed = (!request.FeatureSettings.TryGetValue("mark", out int mark) || mark != 0) && HasUnattachedEnclosingMark(tokens, attachments);
            if (enclosed && variable) return null;
            if (variable) {
                List<int> nominalVisual = ResolveTypographyVisualOrder(request, tokens, attachments, starts, levels, out int[] nominalClusters);
                return CompleteNominalTypography(request, font, tokens, attachments, nominalClusters, nominalVisual,
                    (paragraphLevel & 1) == 1 ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight);
            }
            OfficeOpenTypeGlyphPositioning[] positions;
            bool kerning = !request.FeatureSettings.TryGetValue("kern", out int kern) || kern != 0;
            bool cursive = !request.FeatureSettings.TryGetValue("curs", out int curs) || curs != 0;
            bool distances = !request.FeatureSettings.TryGetValue("dist", out int dist) || dist != 0;
            var rightToLeft = new bool[tokens.Count];
            for (int index = 0; index < tokens.Count; index++)
                rightToLeft[index] = (TypographyLevel(tokens[index].TextIndex, starts, levels) & 1) == 1;
            var options = new OfficeOpenTypePositioningOptions(kerning, cursive, rightToLeft, distances, attachments,
                combinedPositioning || marksInOrder ? request.FeatureSettings : null, marksInOrder);
            List<int> visual;
            int[] logicalClusters;
            if (cached.Substitution == null && !marksInOrder && !attachments.Any(item => item.IsMark) && kerning) {
                // Preserve the established simple-font visual positioning route;
                // source controls now remain explicit zero-advance glyphs.
                visual = ResolveTypographyVisualOrder(request, tokens, attachments, starts, levels, out logicalClusters);
                if (!TryPositionVisualTypography(font, tokens, visual, request, out positions)) return null;
                // That route reads pair kerning only. A font with cursive attachment or
                // distances takes the logical GPOS route, which owns curs and dist alongside kern.
                if ((cursive && cached.HasCursiveFeature || distances && cached.HasDistancesFeature)
                    && !TryPositionTypography(font, tokens, request, out positions, options)) return null;
            } else {
                if (!TryPositionTypography(font, tokens, request, out positions, options)) return null;
                visual = ResolveTypographyVisualOrder(request, tokens, attachments, starts, levels, out logicalClusters);
            }
            enclosed = enclosed && (!marksInOrder || HasUnattachedEnclosingMark(tokens, attachments));
            if (enclosed && !TryCenterEnclosingMarks(reader, tokens, attachments, positions, request.CancellationToken)) return null;
            OfficeTextShapingResult result = CompleteTypography(request, reader, tokens, attachments, positions, logicalClusters, visual,
                (paragraphLevel & 1) == 1 ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight, indic || mainlandSyllables);
            if (cacheProfile && result.Glyphs.Count <= 256) cached.RememberProfileRun(profileKey, result);
            return result;
        } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidDataException or OverflowException or
            ArgumentOutOfRangeException or IndexOutOfRangeException) { return null; }
    }

    private static bool RequiresCursiveAttachment(OfficeTextShapingRequest request) {
        if (request.FeatureSettings.TryGetValue("curs", out int curs) && curs == 0) return false;
        object key = request.FontProgramCacheKeyForShaping ?? request.FontDataForShaping;
        TypographyFont cached = TypographyFonts.GetValue(key, _ => new TypographyFont(request));
        return cached.HasCursiveFeature;
    }

    private static bool ApplyTypographySubstitutions(OfficeOpenTypeSubstitution? substitution,
        IOfficeFontProgram font, List<OfficeOpenTypeSubstitution.GlyphToken> tokens, OfficeTextShapingRequest request,
        int[] scalarStarts, byte[] levels) {
        if (substitution == null) return TryApplySimpleTypographyJoining(font, tokens, request);
        OfficeOpenTypeSubstitution.ScriptShapingContext context = substitution.CreateScriptShapingContext(
            request.Text, request.FeatureSettings, request.Language, request.CancellationToken);
        var output = new List<OfficeOpenTypeSubstitution.GlyphToken>(tokens.Count);
        var scripts = new string[tokens.Count];
        string inherited = string.Empty;
        for (int index = 0; index < tokens.Count; index++) {
            context.Charge();
            int scalar = tokens[index].Scalar;
            string script = OfficeIndicProfiles.ScriptTag(scalar) ?? OfficeSoutheastAsianProfiles.ScriptTag(scalar) ?? (OfficeOpenTypeGlyphFilter.IsUnicodeMark(scalar) ? string.Empty
                : OfficeTextElements.IsSharedArabicPunctuation(scalar) ? string.Empty
                : OfficeTextElements.IsJoiningScriptScalar(scalar) ? "arab"
                : scalar is >= 0x0590 and <= 0x05FF ? "hebr"
                : OfficeTextElements.IsThaana(scalar) ? "thaa"
                : scalar is >= 0x0041 and <= 0x024F or >= 0x1E00 and <= 0x1EFF ? "latn" : string.Empty);
            if (script.Length > 0) inherited = script;
            scripts[index] = inherited;
        }
        string following = "latn";
        for (int index = tokens.Count - 1; index >= 0; index--) {
            context.Charge();
            if (scripts[index].Length == 0) scripts[index] = following;
            else following = scripts[index];
        }
        for (int start = 0; start < tokens.Count;) {
            context.Charge();
            string script = scripts[start];
            byte level = TypographyLevel(tokens[start].TextIndex, scalarStarts, levels);
            int end = start + 1;
            while (end < tokens.Count && scripts[end] == script
                && TypographyLevel(tokens[end].TextIndex, scalarStarts, levels) == level) { context.Charge(); end++; }
            var segment = tokens.GetRange(start, end - start);
            if (script == "arab") {
                if (!substitution.TryApplyArabicDefaults(segment, request.FeatureSettings, request.Language,
                    request.CancellationToken, request.Text, context)) return false;
            } else if (script == "sinh") {
                if (!substitution.TryApplySinhalaDefaults(segment, context)) return false;
            } else if (OfficeIndicProfiles.IsActiveTag(script)) {
                if (!substitution.TryApplyIndicDefaults(segment, script, context)) return false;
            } else if (OfficeSoutheastAsianProfiles.IsActiveTag(script)) {
                if (!substitution.TryApplyThaiLaoDefaults(segment, script, context)) return false;
            } else if (OfficeSoutheastAsianProfiles.IsMainlandSyllableTag(script)) {
                if (!substitution.TryApplyMainlandSyllableDefaults(segment, script, context)) return false;
            } else if (!substitution.TryApplyMarkScriptDefaults(segment, request.FeatureSettings, script,
                request.Language, request.CancellationToken, request.Text, context)) return false;
            output.AddRange(segment);
            start = end;
        }
        tokens.Clear(); tokens.AddRange(output);
        return true;
    }

    // A ligature that consumed a later grapheme's base owns that grapheme's cluster, so
    // the grapheme's remaining marks join the ligature's cluster, as reference shaping
    // merges clusters over a ligature's source span.
    private static void MergeLigatureClusters(List<OfficeOpenTypeSubstitution.GlyphToken> tokens,
        CancellationToken cancellationToken) {
        int ownerCluster = -1, ownerEnd = -1;
        for (int index = 0; index < tokens.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeOpenTypeSubstitution.GlyphToken token = tokens[index];
            if (ownerCluster >= 0 && token.ClusterStart > ownerCluster && token.ClusterStart < ownerEnd)
                tokens[index] = token = token.WithClusterStart(ownerCluster);
            int end = token.TextIndex + token.UnicodeText.Length;
            if (token.ClusterStart != ownerCluster) { ownerCluster = token.ClusterStart; ownerEnd = end; }
            else ownerEnd = Math.Max(ownerEnd, end);
        }
    }

    private static bool TryPositionTypography(IOfficeFontProgram font,
        IReadOnlyList<OfficeOpenTypeSubstitution.GlyphToken> tokens, OfficeTextShapingRequest request,
        out OfficeOpenTypeGlyphPositioning[] positions, OfficeOpenTypePositioningOptions? options = null) {
        if (font is OfficeTrueTypeFont trueType)
            return trueType.TryPositionGlyphRun(tokens, request.Language, request.CancellationToken, out positions, rejectMarkAdjustments: true, options);
        if (font is OfficeOpenTypeCffFont cff)
            return cff.TryPositionGlyphRun(tokens, request.Language, request.CancellationToken, out positions, rejectMarkAdjustments: true, options);
        positions = Array.Empty<OfficeOpenTypeGlyphPositioning>();
        return false;
    }

    // Resolve attachment origins in logical dependency order, after allocating the visual
    // pens. Anchor deltas have no bidi-dependent sign and never consume additional advance.
    private static OfficeTextShapingResult CompleteTypography(OfficeTextShapingRequest request,
        OfficeOpenTypeReader reader, List<OfficeOpenTypeSubstitution.GlyphToken> tokens,
        OfficeOpenTypeMarkAttachment[] attachments, OfficeOpenTypeGlyphPositioning[] positions,
        int[] logicalClusters, List<int> visual, OfficeTextDirection direction, bool indic) {
        int[] advances = new int[tokens.Count], pen = new int[tokens.Count], penY = new int[tokens.Count];
        int cursor = 0, cursorY = 0;
        foreach (int index in visual) {
            request.CancellationToken.ThrowIfCancellationRequested();
            // Positioning admits only placement on marks, from lookups after attachment.
            bool control = OfficeManagedTextShaper.IsNonPaintingControl(tokens[index].Scalar);
            bool zero = ZeroTypographyAdvance(tokens[index], attachments[index], request.Text, logicalClusters[index]);
            // A Burmese mark loses its own width before positioning, so an adjustment of the font still applies.
            bool adjustable = zero && !control && OfficeSoutheastAsianProfiles.ScriptTag(tokens[index].Scalar) == "mym2";
            if (zero && !adjustable
                && (control && (positions[index].XPlacement != 0 || positions[index].YPlacement != 0)
                    || positions[index].XAdvance != 0 || positions[index].YAdvance != 0))
                throw new InvalidDataException("A zero-advance mark cannot discard font positioning.");
            pen[index] = cursor; penY[index] = cursorY;
            advances[index] = zero ? positions[index].XAdvance
                : checked(reader.AdvanceWidth(tokens[index].GlyphId) + positions[index].XAdvance);
            cursor = checked(cursor + advances[index]);
            cursorY = checked(cursorY + positions[index].YAdvance);
        }
        var originX = new int[tokens.Count]; var originY = new int[tokens.Count];
        for (int index = 0; index < tokens.Count; index++) {
            request.CancellationToken.ThrowIfCancellationRequested();
            OfficeOpenTypeMarkAttachment attachment = attachments[index];
            int parent = attachment.ParentGlyphIndex;
            if (parent >= index) throw new InvalidDataException("A mark attachment must refer to an earlier logical glyph.");
            originX[index] = parent < 0 ? checked(pen[index] + positions[index].XPlacement)
                : checked(originX[parent] + attachment.DeltaX + positions[index].XPlacement);
            originY[index] = parent < 0 ? checked(penY[index] + positions[index].YPlacement)
                : checked(originY[parent] + attachment.DeltaY + positions[index].YPlacement);
        }
        var glyphs = new List<OfficeShapedGlyph>(tokens.Count);
        var clusters = new int[tokens.Count];
        Dictionary<int, int>? indicSpans = indic ? GetIndicSourceSpans(tokens, logicalClusters, request) : null;
        foreach (int index in visual) {
            OfficeOpenTypeSubstitution.GlyphToken token = tokens[index];
            int offsetX = checked(originX[index] - pen[index]);
            int offsetY = checked(originY[index] - penY[index]);
            int advanceY = positions[index].YAdvance;
            int cluster = logicalClusters[index];
            clusters[glyphs.Count] = cluster;
            int sourceIndex = token.TextIndex;
            string source = token.UnicodeText;
            if (indicSpans != null && indicSpans.TryGetValue(cluster, out int length)) {
                if (length > 0 && !OfficeManagedTextShaper.IsNonPaintingControl(token.Scalar)) {
                    source = request.Text.Substring(cluster, length);
                    sourceIndex = cluster;
                    indicSpans[cluster] = 0;
                } else {
                    source = string.Empty;
                }
            }
            glyphs.Add(source.Length == 0
                ? OfficeShapedGlyph.CreatePositionedUnicodeContinuation(token.GlyphId, sourceIndex,
                    advances[index], advanceY, offsetX, offsetY)
                : new OfficeShapedGlyph(token.GlyphId, source, sourceIndex,
                    advances[index], advanceY, offsetX, offsetY));
        }
        return new OfficeTextShapingResult(glyphs, advanceAdjustments: null, direction, clusters);
    }

    private static bool ZeroTypographyAdvance(OfficeOpenTypeSubstitution.GlyphToken token,
        OfficeOpenTypeMarkAttachment attachment, string source, int clusterStart) {
        if (OfficeManagedTextShaper.IsNonPaintingControl(token.Scalar)) return true;
        if (!attachment.IsMark) return false;
        // Sinhala fonts draw the marks they do not attach over the preceding letter.
        if (OfficeIndicProfiles.ScriptTag(token.Scalar) is string script) return script == "sinh";
        // A shared mark follows the script of the cluster it belongs to. Some
        // Indic spacing marks, including Vedic signs, have a font-defined advance.
        return !OfficeIndicProfiles.IsSharedIndic(token.Scalar) ||
            !OfficeIndicProfiles.IsIndic(ReadScalar(source, ref clusterStart));
    }

    // Variable-font results keep each painted glyph's nominal advance for the selected instance;
    // retained controls and unattached marks have zero advance, as on the static route. Without GPOS,
    // enabled kerning is the legacy kern table's pair adjustments, which do not vary.
    private static OfficeTextShapingResult CompleteNominalTypography(OfficeTextShapingRequest request, IOfficeFontProgram font,
        List<OfficeOpenTypeSubstitution.GlyphToken> tokens, OfficeOpenTypeMarkAttachment[] attachments,
        int[] logicalClusters, List<int> visual, OfficeTextDirection direction) {
        var glyphs = new List<OfficeShapedGlyph>(tokens.Count);
        var clusters = new int[tokens.Count];
        var adjustments = new int[tokens.Count];
        bool kerning = !request.FeatureSettings.TryGetValue("kern", out int kern) || kern != 0;
        if (kerning) {
            var glyphIds = new int[visual.Count];
            var scalars = new int[visual.Count];
            for (int index = 0; index < visual.Count; index++) {
                glyphIds[index] = tokens[visual[index]].GlyphId;
                scalars[index] = tokens[visual[index]].Scalar;
            }
            OfficeOpenTypeGlyphPositioning[] positions = PositionGlyphRun(font, glyphIds, scalars, request.CancellationToken);
            for (int index = 0; index < visual.Count && index < positions.Length; index++) {
                OfficeOpenTypeSubstitution.GlyphToken token = tokens[visual[index]];
                if (!attachments[visual[index]].IsMark && !OfficeManagedTextShaper.IsNonPaintingControl(token.Scalar))
                    adjustments[index] = positions[index].XAdvance;
            }
        }
        foreach (int index in visual) {
            request.CancellationToken.ThrowIfCancellationRequested();
            OfficeOpenTypeSubstitution.GlyphToken token = tokens[index];
            clusters[glyphs.Count] = logicalClusters[index];
            if (attachments[index].IsMark || OfficeManagedTextShaper.IsNonPaintingControl(token.Scalar)) {
                glyphs.Add(token.IsUnicodeContinuation
                    ? OfficeShapedGlyph.CreatePositionedUnicodeContinuation(token.GlyphId, token.TextIndex, 0, 0, 0, 0)
                    : new OfficeShapedGlyph(token.GlyphId, token.UnicodeText, token.TextIndex, 0, 0, 0, 0));
            } else {
                glyphs.Add(token.IsUnicodeContinuation
                    ? OfficeShapedGlyph.CreateUnicodeContinuation(token.GlyphId, token.TextIndex, 0, 0)
                    : OfficeShapedGlyph.CreatePositionedUsingNominalAdvance(token.GlyphId, token.UnicodeText, token.TextIndex, 0, 0));
            }
        }
        return new OfficeTextShapingResult(glyphs, adjustments, direction, clusters);
    }

    private readonly record struct ProfileRunKey(string Text, int UnitsPerEm, OfficeTextDirection Direction,
        string? Language, OfficeTextFeatureSettings Features, bool ResolvedDirectionalRun, bool ApplyLatinLigatures);

    private sealed class TypographyFont {
        private const int MaximumProfileRuns = 64;
        private Dictionary<ProfileRunKey, OfficeTextShapingResult>? _profileRuns;

        internal bool TryGetProfileRun(ProfileRunKey key, out OfficeTextShapingResult? result) {
            lock (this) {
                result = null;
                return _profileRuns?.TryGetValue(key, out result) == true;
            }
        }

        internal void RememberProfileRun(ProfileRunKey key, OfficeTextShapingResult result) {
            lock (this) {
                _profileRuns ??= new Dictionary<ProfileRunKey, OfficeTextShapingResult>();
                if (_profileRuns.Count == MaximumProfileRuns) _profileRuns.Clear();
                _profileRuns[key] = result;
            }
        }

        internal TypographyFont(OfficeTextShapingRequest request) {
            Reader = OfficeOpenTypeReader.TryCreate(request.FontDataForShaping);
            Font = LoadShapingFont(request);
            Substitution = OfficeOpenTypeSubstitution.TryCreate(request.FontDataForShaping);
            GlyphFilter = OfficeOpenTypeGlyphFilter.TryCreate(request.FontDataForShaping);
            HasCursiveFeature = Reader != null && OfficeOpenTypeLayoutFeatures.HasFeature(Reader, "GPOS", "curs");
            HasDistancesFeature = Reader != null && OfficeOpenTypeLayoutFeatures.HasFeature(Reader, "GPOS", "dist");
            HasInvariantLayout = Reader != null && !Reader.TryGetTable("GPOS", out _, out _) && !HasFeatureVariations(Reader, "GSUB");
        }

        // A GSUB or GPOS header version 1.1 adds a FeatureVariations offset at byte 10.
        private static bool HasFeatureVariations(OfficeOpenTypeReader reader, string tag) {
            if (!reader.TryGetTable(tag, out int table, out int length)) return false;
            if (length < 10) return true;
            if (reader.ReadUInt16(table + 2) == 0) return false;
            return length < 14 || reader.ReadUInt32(table + 10) != 0;
        }

        /// <summary>Whether glyph selection and placement are the same at every variation instance.</summary>
        internal bool HasInvariantLayout { get; }
        internal OfficeOpenTypeReader? Reader { get; }
        internal OfficeOpenTypeGlyphFilter? GlyphFilter { get; }
        internal bool HasCursiveFeature { get; }
        internal bool HasDistancesFeature { get; }
        internal IOfficeFontProgram? Font { get; }
        internal OfficeOpenTypeSubstitution? Substitution { get; }
    }
}
