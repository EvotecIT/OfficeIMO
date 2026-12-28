namespace OfficeIMO.Drawing;

internal sealed partial class OfficeOpenTypeSubstitution {
    private readonly record struct CachedProfilePlan(List<ArabicFeatureLookup> Lookups, int Operations, int Inspections);
    private readonly Dictionary<(string Script, string? Language, OfficeTextFeatureSettings Settings), CachedProfilePlan> _profilePlans = new();
    private const int MaximumCachedProfilePlans = 4;

    private List<ArabicFeatureLookup>? ReadProfileLookups(string script, ScriptShapingContext context) {
        var key = (script, ShapingLanguageTag(context.Language), context.Settings);
        lock (_profilePlans) {
            if (_profilePlans.TryGetValue(key, out CachedProfilePlan cached)) {
                if (cached.Inspections > MaximumPreflightInspections - context.Inspections) return null;
                context.Inspections += cached.Inspections;
                ChargeOperations(ref context.Operations, cached.Operations);
                return cached.Lookups;
            }
        }
        int operations = context.Operations, inspections = context.Inspections;
        string[] stages = script switch {
            "khmr" => KhmerFeatureStages,
            "mym2" => MyanmarFeatureStages,
            "sinh" => SinhalaFeatureStages,
            _ => OfficeIndicProfiles.IsActiveTag(script) ? IndicFeatureStages : MarkScriptFeatureStages
        };
        List<ArabicFeatureLookup>? lookups = ReadScriptLookups(script, stages, context);
        if (lookups != null) {
            var plan = new CachedProfilePlan(lookups, context.Operations - operations, context.Inspections - inspections);
            lock (_profilePlans) {
                if (_profilePlans.Count < MaximumCachedProfilePlans) _profilePlans[key] = plan;
            }
        }
        return lookups;
    }

    /// <summary>Owns source analysis, feature selection and work limits for one complete script-shaping request.</summary>
    internal sealed class ScriptShapingContext {
        private readonly OfficeOpenTypeSubstitution _owner;
        private readonly Dictionary<string, List<ArabicFeatureLookup>?> _lookups = new(StringComparer.Ordinal);
        private string?[]? _joining;
        private bool? _hasVariationSelectors;
        private readonly int[]? _joiningControls;
        internal int Operations, Inspections;

        internal ScriptShapingContext(OfficeOpenTypeSubstitution owner, string source,
            OfficeTextFeatureSettings settings, string? language, CancellationToken cancellationToken) {
            _owner = owner; Source = source; Settings = settings; Language = language; CancellationToken = cancellationToken;
            Filter = OfficeOpenTypeGlyphFilter.TryCreate(owner._reader.Data)
                ?? throw new InvalidDataException("The font's glyph filtering is unavailable.");
            int firstControl = -1;
            for (int index = 0; index < source.Length; index++) {
                Charge();
                if (firstControl < 0 && IsJoiningControl(source[index])) firstControl = index;
            }
            if (firstControl >= 0) {
                _joiningControls = new int[checked(source.Length + 1)];
                for (int index = firstControl; index < source.Length; index++) {
                    Charge();
                    _joiningControls[index + 1] = _joiningControls[index] + (IsJoiningControl(source[index]) ? 1 : 0);
                }
            }
        }

        internal string Source { get; }
        internal OfficeTextFeatureSettings Settings { get; }
        internal string? Language { get; }
        internal CancellationToken CancellationToken { get; }
        internal OfficeOpenTypeGlyphFilter Filter { get; }
        internal bool HasVariationSelectors => _hasVariationSelectors ??= OfficeTextElements.ContainsVariationSelector(Source);
        internal bool HasJoiningControls => _joiningControls != null;
        internal string?[]? Joining => _joining ??= OfficeArabicTextShaper.GetOpenTypeJoiningForms(Source, Charge);

        internal void Charge() {
            CancellationToken.ThrowIfCancellationRequested();
            ChargeOperations(ref Operations, 1);
        }

        internal List<ArabicFeatureLookup>? Lookups(string script) {
            if (!_lookups.TryGetValue(script, out List<ArabicFeatureLookup>? lookups)) {
                lookups = OfficeSoutheastAsianProfiles.UsesManagedPositioning(script) ? _owner.ReadProfileLookups(script, this) : _owner.ReadScriptLookups(
                    script, script == "arab" ? ArabicFeatureStages : MarkScriptFeatureStages, this);
                _lookups.Add(script, lookups);
            }
            return lookups;
        }

        /// <summary>Whether a syllable at <paramref name="offset"/> takes the Indic initial form: the character before
        /// it is not a letter, mark or format character. Unlike UAX #29 words, a digit before the syllable does not
        /// join it, so the matra in "১কে" still takes its initial form.</summary>
        internal bool IsWordStart(int offset) {
            Charge();
            if (offset <= 0) return true;
            if (offset > Source.Length) throw new InvalidDataException("GSUB source positions are not in logical order.");
            int previous = offset - 1;
            if (previous > 0 && char.IsLowSurrogate(Source[previous]) && char.IsHighSurrogate(Source[previous - 1])) previous--;
            return System.Globalization.CharUnicodeInfo.GetUnicodeCategory(Source, previous) is not (
                System.Globalization.UnicodeCategory.Format or System.Globalization.UnicodeCategory.OtherNotAssigned
                or System.Globalization.UnicodeCategory.PrivateUse or System.Globalization.UnicodeCategory.Surrogate
                or System.Globalization.UnicodeCategory.UppercaseLetter or System.Globalization.UnicodeCategory.LowercaseLetter
                or System.Globalization.UnicodeCategory.TitlecaseLetter or System.Globalization.UnicodeCategory.ModifierLetter
                or System.Globalization.UnicodeCategory.OtherLetter or System.Globalization.UnicodeCategory.NonSpacingMark
                or System.Globalization.UnicodeCategory.SpacingCombiningMark or System.Globalization.UnicodeCategory.EnclosingMark);
        }

        /// <summary>Whether the source between two glyphs holds a control that separates them for substitutions.</summary>
        internal bool HasSegmentingControl(int before, int after, bool arabic) {
            Charge();
            if (after > Source.Length) throw new InvalidDataException("GSUB source positions are not in logical order.");
            if (_joiningControls == null || after <= before || _joiningControls[after] == _joiningControls[before]) return false;
            for (int index = before; index < after; index++) {
                Charge();
                if (IsSegmentingControl(Source[index], arabic)) return true;
            }
            return false;
        }
    }

    internal ScriptShapingContext CreateScriptShapingContext(string source, OfficeTextFeatureSettings settings,
        string? language, CancellationToken cancellationToken) => new(this, source, settings, language, cancellationToken);
}
