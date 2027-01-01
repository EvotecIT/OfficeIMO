namespace OfficeIMO.Drawing;

internal sealed partial class OfficeOpenTypeSubstitution {
    private static readonly string[] ArabicFeatureStages = { "ccmp", "locl", "isol", "fina", "medi", "init", "rlig", "rclt", "calt", "liga", "clig", "mset" };
    private static readonly string[] MarkScriptFeatureStages = { "ccmp", "locl", "rlig", "calt", "liga", "clig" };
    private static readonly string[] KhmerFeatureStages = {
        "ccmp", "locl", "pref", "blwf", "abvf", "pstf", "pres", "blws", "abvs", "psts", "clig", "liga"
    };
    private static readonly string[] MyanmarFeatureStages = {
        "locl", "ccmp", "rphf", "pref", "blwf", "pstf", "pres", "abvs", "blws", "psts", "clig", "liga"
    };
    private static readonly string[] SinhalaFeatureStages = {
        "locl", "ccmp", "rphf", "akhn", "blwf", "pstf", "vatu", "pres", "abvs", "blws", "psts", "calt", "clig", "liga"
    };
    private static readonly string[] IndicFeatureStages = {
        "locl", "ccmp", "nukt", "akhn", "rphf", "rkrf", "pref", "blwf", "half", "pstf", "vatu", "cjct",
        "init", "pres", "abvs", "blws", "psts", "haln", "calt"
    };

    /// <summary>Applies selected Arabic script features to nominal glyphs in logical source order.</summary>
    /// <remarks>
    /// The caller supplies one script segment. Source controls participate in joining even when
    /// omitted from the glyph list. Unsupported lookups decline the entire operation without
    /// publishing a partly shaped run. Visual bidi ordering belongs to the caller afterwards.
    /// </remarks>
    internal bool TryApplyArabicDefaults(List<GlyphToken> glyphs, OfficeTextFeatureSettings settings,
        string? language, CancellationToken cancellationToken, string sourceText, ScriptShapingContext? context = null) =>
        TryApplyScriptDefaults(glyphs, settings, "arab", language, cancellationToken, sourceText, context);

    /// <summary>Composes nominal Latin, Hebrew or Thaana mark runs through the selected font script before GPOS attachment.</summary>
    internal bool TryApplyMarkScriptDefaults(List<GlyphToken> glyphs, OfficeTextFeatureSettings settings,
        string scriptTag, string? language, CancellationToken cancellationToken, string sourceText, ScriptShapingContext? context = null) {
        if (scriptTag is not ("latn" or "hebr" or "thaa")) return false;
        return TryApplyScriptDefaults(glyphs, settings, scriptTag, language, cancellationToken, sourceText, context);
    }

    private bool TryApplyScriptDefaults(List<GlyphToken> glyphs, OfficeTextFeatureSettings settings,
        string script, string? language, CancellationToken cancellationToken, string sourceText, ScriptShapingContext? context) {
        ArgumentNullException.ThrowIfNull(glyphs);
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(sourceText);
        cancellationToken.ThrowIfCancellationRequested();
        try {
            context ??= CreateScriptShapingContext(sourceText, settings, language, cancellationToken);
            string?[]? joining = script == "arab" ? context.Joining : Array.Empty<string?>();
            if (joining == null) return false;
            List<ArabicFeatureLookup>? lookups = context.Lookups(script);
            if (lookups == null) return false;
            var result = new List<GlyphToken>(glyphs);
            context.Charge();
            foreach (ArabicFeatureLookup lookup in lookups) {
                context.Charge();
                ApplyScriptLookup(result, lookup, joining, context, script == "arab");
            }
            AssignLigatureSources(result, context);
            glyphs.Clear(); glyphs.AddRange(result);
            return true;
        } catch (Exception exception) when (exception is InvalidDataException || exception is OverflowException
            || exception is ArgumentOutOfRangeException || exception is IndexOutOfRangeException) { return false; }
    }

    private List<ArabicFeatureLookup>? ReadScriptLookups(string scriptTag, string[] stages, ScriptShapingContext context) {
        OfficeTextFeatureSettings settings = context.Settings;
        CancellationToken cancellationToken = context.CancellationToken;
        int[]? features = ReadScriptFeatureIndexes(scriptTag, context.Language, context, out int requiredFeature);
        if (features == null) return null;
        var result = new List<ArabicFeatureLookup>();
        foreach (int featureIndex in features) {
            context.Charge();
            string tag = ReadTag(_featureList + 2 + featureIndex * 6);
            if (scriptTag == "arab" && tag == "stch" && (!settings.TryGetValue(tag, out int stretch) || stretch != 0)) return null;
            if (featureIndex == requiredFeature && Array.IndexOf(stages, tag) < 0) return null;
            if (Array.IndexOf(stages, tag) < 0 && settings.TryGetValue(tag, out int value) && value > 0) return null;
        }
        // Feature order is the Arabic shaping sequence; each feature's lookup order follows
        // LookupList order, with repeated references applied only once in that stage.
        foreach (string stage in stages) {
            context.Charge();
            var stageLookups = new SortedSet<int>();
            int stageValue = settings.TryGetValue(stage, out int authored) ? authored : 1;
            foreach (int featureIndex in features) {
                context.Charge();
                int record = _featureList + 2 + featureIndex * 6;
                if (ReadTag(record) != stage) continue;
                int value = featureIndex == requiredFeature ? 1 : stageValue;
                if (value <= 0) continue;
                int feature = Relative(_featureList, _reader.ReadUInt16(record + 4), 4);
                int count = _reader.ReadUInt16(feature + 2);
                if (count > MaximumLookupRecords) return null;
                Ensure(feature + 4, checked(count * 2));
                for (int index = 0; index < count; index++) {
                    context.Charge();
                    stageLookups.Add(_reader.ReadUInt16(feature + 4 + index * 2));
                }
            }
            bool joining = scriptTag == "arab" && stage is "isol" or "fina" or "medi" or "init";
            foreach (int lookup in stageLookups) {
                int beforeInspections = context.Inspections;
                var filters = new LookupFilterUse();
                if (!CanApplyLookup(lookup, 0, ref context.Inspections, cancellationToken,
                    allowLigatures: !joining, filters: filters)) return null;
                ChargeOperations(ref context.Operations, context.Inspections - beforeInspections);
                result.Add(new ArabicFeatureLookup(lookup, stageValue <= 0 ? 1 : stageValue, joining ? stage : null, stage,
                    filters.SkipsMarks || filters.SkipsBasesOrLigatures, filters.FormsLigatures));
            }
        }
        return result;
    }

    /// <summary>Admits nominal Latin only when its selected language system requires no substitution feature.</summary>
    internal bool CanRetainNominalLatin(string source, string? language, CancellationToken cancellationToken) {
        var context = CreateScriptShapingContext(source, OfficeTextFeatureSettings.Default, language, cancellationToken);
        return ReadScriptFeatureIndexes("latn", language, context, out int required) != null && required < 0;
    }

    private int[]? ReadScriptFeatureIndexes(string scriptTag, string? language, ScriptShapingContext context, out int requiredFeature) {
        requiredFeature = -1;
        int scriptList = Relative(_table, _reader.ReadUInt16(_table + 4), 2);
        int scriptCount = _reader.ReadUInt16(scriptList);
        if (scriptCount > MaximumFeatureRecords) return null;
        Ensure(scriptList + 2, checked(scriptCount * 6));
        int script = 0;
        for (int index = 0; index < scriptCount; index++) {
            context.Charge();
            int record = scriptList + 2 + index * 6;
            string candidate = ReadTag(record);
            if (candidate == scriptTag) { script = Relative(scriptList, _reader.ReadUInt16(record + 4), 4); break; }
            if (scriptTag is "latn" or "hebr" or "thaa" && candidate == "DFLT")
                script = Relative(scriptList, _reader.ReadUInt16(record + 4), 4);
        }
        if (script == 0) return scriptTag is "latn" or "hebr" or "thaa" ? Array.Empty<int>() : null;
        string? languageTag = ShapingLanguageTag(language);
        int selected = _reader.ReadUInt16(script);
        int languageCount = _reader.ReadUInt16(script + 2);
        if (languageCount > MaximumFeatureRecords) return null;
        Ensure(script + 4, checked(languageCount * 6));
        for (int index = 0; index < languageCount && languageTag != null; index++) {
            context.Charge();
            int record = script + 4 + index * 6;
            if (ReadTag(record) == languageTag) { selected = _reader.ReadUInt16(record + 4); break; }
        }
        if (selected == 0) return null;
        int langSys = Relative(script, selected, 6);
        // Reserved LookupOrder offsets are not an alternate shaping algorithm.
        if (_reader.ReadUInt16(langSys) != 0) return null;
        int count = _reader.ReadUInt16(langSys + 4);
        if (count > MaximumFeatureRecords) return null;
        Ensure(langSys + 6, checked(count * 2));
        Ensure(_featureList, 2);
        int total = _reader.ReadUInt16(_featureList);
        if (total > MaximumFeatureRecords) return null;
        Ensure(_featureList + 2, checked(total * 6));
        var indexes = new SortedSet<int>();
        int required = _reader.ReadUInt16(langSys + 2);
        if (required != ushort.MaxValue) { requiredFeature = required; indexes.Add(required); }
        for (int index = 0; index < count; index++) { context.Charge(); indexes.Add(_reader.ReadUInt16(langSys + 6 + index * 2)); }
        var result = new int[indexes.Count];
        int output = 0;
        foreach (int index in indexes) { context.Charge(); if (index >= total) return null; result[output++] = index; }
        return result;
    }

    private static string? ShapingLanguageTag(string? language) {
        if (string.IsNullOrEmpty(language)) return null;
        string primary = language!.Split('-')[0].ToLowerInvariant();
        return primary switch {
            "ar" => "ARA ", "fa" => "FAR ", "ur" => "URD ", "ps" => "PAS ",
            "sd" => "SND ", "ug" => "UYG ", "ku" => "KUR ", "he" => "IWR ",
            "yi" => "JII ", "tr" => "TRK ", "az" => "AZE ", "lt" => "LTH ",
            "nl" => "NLD ", "de" => "DEU ", "en" => "ENG ",
            "ml" => "MAL ", "kn" => "KAN ", "te" => "TEL ", "ta" => "TAM ", "or" => "ORI ", "gu" => "GUJ ", "pa" => "PAN ", "bn" => "BEN ", "as" => "ASM ", "hi" => "HIN ", "mr" => "MAR ", "ne" => "NEP ", "sa" => "SAN ", "si" => "SNH ", _ => OfficeSoutheastAsianProfiles.LanguageTag(primary)
        };
    }

    private void ApplyScriptLookup(List<GlyphToken> glyphs, ArabicFeatureLookup feature, string?[] joining,
        ScriptShapingContext context, bool arabic) {
        // Outside Arabic joining, ZWJ is an ordinary GSUB input: emoji ZWJ sequences
        // (UTS #51) list it as a ligature component, and a ligature that does not
        // list it still cannot match across its glyph. ZWNJ always separates.
        if (!context.HasJoiningControls) {
            ApplyIndependentlyFilteredLookup(glyphs, feature, context, joining: joining);
            return;
        }
        // Split before filtering, so an ignored mark cannot migrate across a control's barrier.
        var result = new List<GlyphToken>(glyphs.Count);
        int start = 0, reached = -1;
        for (int index = 0; index <= glyphs.Count; index++) {
            context.Charge();
            bool control = index < glyphs.Count && IsSegmentingControl(glyphs[index].Scalar, arabic);
            // A control can also be absent from the glyphs. Reordered marks keep the furthest source position.
            if (index < glyphs.Count && !control && (index == start || !context.HasSegmentingControl(reached, glyphs[index].TextIndex, arabic))) {
                reached = Math.Max(reached, glyphs[index].TextIndex);
                continue;
            }
            if (index > start) {
                List<GlyphToken> segment = glyphs.GetRange(start, index - start);
                ApplyIndependentlyFilteredLookup(segment, feature, context, joining: joining);
                result.AddRange(segment);
            }
            if (index == glyphs.Count) break;
            // The caller has already admitted a control's non-painting glyph. Neither
            // substitutions nor GDEF filtering may drop its source ownership.
            if (control) result.Add(glyphs[index]);
            start = control ? index + 1 : index;
            reached = glyphs[index].TextIndex;
        }
        glyphs.Clear();
        glyphs.AddRange(result);
    }

    private static bool IsJoiningControl(int scalar) => scalar is 0x200C or 0x200D;

    private static bool IsSegmentingControl(int scalar, bool arabic) => arabic ? IsJoiningControl(scalar) : scalar == 0x200C;

    /// <summary>
    /// Gives each ligature the contiguous logical text it covers. A mark it skipped, such as the vowel inside a
    /// lam-alef, keeps its glyph and source index as a continuation of the ligature's cluster.
    /// </summary>
    private static void AssignLigatureSources(List<GlyphToken> glyphs, ScriptShapingContext context) {
        string source = context.Source;
        for (int index = 0; index < glyphs.Count; index++) {
            context.Charge();
            GlyphToken owner = glyphs[index];
            // A mark-only composition can be an empty continuation at its base's source index.
            // Rebuilding it from that index would invent ownership.
            if (owner.LigatureComponentTextIndexes == null || owner.IsUnicodeContinuation) continue;
            int end = owner.TextIndex + owner.UnicodeText.Length;
            foreach (int component in owner.LigatureComponentTextIndexes) {
                context.Charge();
                if ((uint)component >= (uint)source.Length) throw new InvalidDataException("A GSUB component has no logical source.");
                end = Math.Max(end, component + (char.IsHighSurrogate(source[component])
                    && component + 1 < source.Length && char.IsLowSurrogate(source[component + 1]) ? 2 : 1));
            }
            if (end > source.Length) throw new InvalidDataException("A GSUB ligature exceeds its logical source.");
            glyphs[index] = owner.WithSource(source.Substring(owner.TextIndex, end - owner.TextIndex), continuation: false);
            for (int following = index + 1; following < glyphs.Count; following++) {
                context.Charge();
                GlyphToken token = glyphs[following];
                if (token.TextIndex >= end) {
                    if (OfficeOpenTypeGlyphFilter.IsUnicodeMark(token.Scalar)) continue;
                    break;
                }
                if (token.TextIndex > owner.TextIndex)
                    glyphs[following] = token.WithSource(string.Empty, continuation: true).WithClusterStart(owner.ClusterStart);
            }
        }
    }

    internal readonly struct ArabicFeatureLookup {
        internal ArabicFeatureLookup(int lookupIndex, int value, string? joiningForm, string stage, bool requiresGlyphFiltering, bool formsLigatures) {
            LookupIndex = lookupIndex;
            Value = value;
            JoiningForm = joiningForm;
            Stage = stage;
            RequiresGlyphFiltering = requiresGlyphFiltering;
            FormsLigatures = formsLigatures;
        }
        internal int LookupIndex { get; }
        internal int Value { get; }
        internal string? JoiningForm { get; }
        internal string Stage { get; }
        internal bool RequiresGlyphFiltering { get; }
        internal bool FormsLigatures { get; }
    }
}
