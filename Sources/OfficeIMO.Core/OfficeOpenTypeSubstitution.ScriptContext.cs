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
        private HashSet<int>? _wordBoundaries;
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

        internal bool IsWordStart(int offset) {
            if (_wordBoundaries == null) {
                ChargeOperations(ref Operations, Source.Length);
                _wordBoundaries = new HashSet<int>(global::OfficeIMO.TextAnalysis.UnicodeTextSegmenter.GetWordBoundaries(Source));
            }
            return _wordBoundaries.Contains(offset);
        }

        internal bool HasJoiningControl(GlyphToken before, GlyphToken after) {
            Charge();
            if (before.TextIndex < 0 || after.TextIndex > Source.Length || after.TextIndex < before.TextIndex)
                throw new InvalidDataException("GSUB source positions are not in logical order.");
            return _joiningControls != null && _joiningControls[after.TextIndex] != _joiningControls[before.TextIndex];
        }
    }

    internal ScriptShapingContext CreateScriptShapingContext(string source, OfficeTextFeatureSettings settings,
        string? language, CancellationToken cancellationToken) => new(this, source, settings, language, cancellationToken);
}
