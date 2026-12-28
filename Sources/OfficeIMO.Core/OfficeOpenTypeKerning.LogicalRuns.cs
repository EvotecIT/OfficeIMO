namespace OfficeIMO.Drawing;

/// <summary>Selects the logical GPOS features beyond default pair kerning.</summary>
internal sealed class OfficeOpenTypePositioningOptions {
    internal OfficeOpenTypePositioningOptions(bool kerning, bool cursive, IReadOnlyList<bool>? rightToLeft, bool distances = false,
        OfficeOpenTypeMarkAttachment[]? attachments = null, OfficeTextFeatureSettings? markSettings = null, bool attachesAllMarks = false) {
        Kerning = kerning; Cursive = cursive; RightToLeft = rightToLeft; Distances = distances; Attachments = attachments;
        MarkSettings = markSettings; AttachesAllMarks = attachesAllMarks;
    }
    /// <summary>Whether GPOS <c>kern</c> and the legacy kern table apply.</summary>
    internal bool Kerning { get; }
    /// <summary>Whether GPOS <c>curs</c> cursive attachment applies.</summary>
    internal bool Cursive { get; }
    /// <summary>Per-token run direction for cursive attachment; null derives it from each token's script.</summary>
    internal IReadOnlyList<bool>? RightToLeft { get; }
    /// <summary>Whether the default-on GPOS <c>dist</c> feature applies, as emoji fonts use to space ZWJ sequence parts.</summary>
    internal bool Distances { get; }
    /// <summary>
    /// Resolved mark attachments of the same run. With them, a placement-only adjustment to a mark composes
    /// with its anchor in LookupList order instead of declining the run.
    /// </summary>
    internal OfficeOpenTypeMarkAttachment[]? Attachments { get; }
    /// <summary>Feature settings for marks that this pass attaches itself, or null when they were attached beforehand.</summary>
    internal OfficeTextFeatureSettings? MarkSettings { get; }
    /// <summary>Whether this pass attaches the marks of every script, not only of the Indic and Southeast Asian ones.</summary>
    internal bool AttachesAllMarks { get; }
}

internal sealed partial class OfficeOpenTypeKerning {
    /// <summary>
    /// Applies default kern lookups before visual reordering. Context and ignored glyphs are
    /// interpreted in logical order; the caller carries each result with its source token.
    /// </summary>
    /// <remarks>Unsupported active positioning declines the run instead of dropping its adjustments.</remarks>
    internal bool TryPositionRun(IReadOnlyList<OfficeOpenTypeSubstitution.GlyphToken> logicalTokens,
        string? language, CancellationToken cancellationToken, out OfficeOpenTypeGlyphPositioning[] positions,
        bool rejectMarkAdjustments = false, OfficeOpenTypePositioningOptions? options = null) {
        ArgumentNullException.ThrowIfNull(logicalTokens);
        cancellationToken.ThrowIfCancellationRequested();
        positions = new OfficeOpenTypeGlyphPositioning[logicalTokens.Count];
        try {
            // Reading a font's tables costs far more than positioning a short run, so each font is read once.
            OfficeOpenTypeReader? reader = _positioningReader.Value;
            OfficeOpenTypeGlyphFilter? filter = _positioningFilter.Value;
            if (reader == null || filter == null) return false;
            if (options?.RightToLeft != null && options.RightToLeft.Count != logicalTokens.Count)
                throw new ArgumentException("Run directions must match the glyph run.", nameof(options));
            var run = new LogicalPositioningRun(this, reader, filter, logicalTokens, language,
                cancellationToken, positions, rejectMarkAdjustments, options);
            run.Apply();
            return true;
        } catch (Exception exception) when (exception is InvalidDataException or OverflowException
            or ArgumentOutOfRangeException or IndexOutOfRangeException) {
            positions = Array.Empty<OfficeOpenTypeGlyphPositioning>();
            return false;
        }
    }

    private int FindPositioningLanguageSystem(int script, string? language, PositioningWorkBudget budget) {
        if (!InPositioningBounds(script, 4, budget)) return -1;
        int relative = ReadUInt16(script);
        int selected = relative == 0 ? -1 : checked(script + relative);
        string? primary = language?.Split('-')[0].ToLowerInvariant();
        string? tag = primary switch {
            "ar" => "ARA ", "fa" => "FAR ", "ur" => "URD ", "ps" => "PAS ",
            "sd" => "SND ", "ug" => "UYG ", "ku" => "KUR ", "he" or "iw" => "IWR ",
            "en" => "ENG ", "fr" => "FRA ", "de" => "DEU ", "tr" => "TRK ",
            "ml" => "MAL ", "kn" => "KAN ", "te" => "TEL ", "ta" => "TAM ", "or" => "ORI ", "gu" => "GUJ ", "pa" => "PAN ", "bn" => "BEN ", "as" => "ASM ", "hi" => "HIN ", "mr" => "MAR ", "ne" => "NEP ", "sa" => "SAN ", "si" => "SNH ", _ => OfficeSoutheastAsianProfiles.LanguageTag(primary)
        };
        // Preserve the original default-language route for callers without a language hint.
        if (tag != null) {
            int count = ReadUInt16(script + 2);
            if (!InPositioningBounds(script + 4, checked(count * 6), budget)) return -1;
            for (int index = 0; index < count; index++) {
                budget.Charge();
                int record = script + 4 + index * 6;
                if (TagEquals(record, tag)) { selected = checked(script + ReadUInt16(record + 4)); break; }
            }
        }
        return selected >= 0 && InPositioningBounds(selected, 6, budget) ? selected : -1;
    }

    /// <summary>One bounded logical GPOS pass, sharing pair decoding with ordinary font consumers.</summary>
    private sealed partial class LogicalPositioningRun {
        private const int MaximumContextGlyphs = 64;
        private const int MaximumRecords = 4096;
        private const int MaximumNesting = 8;
        private readonly OfficeOpenTypeKerning _owner;
        private readonly OfficeOpenTypeGlyphFilter _filter;
        private readonly IReadOnlyList<OfficeOpenTypeSubstitution.GlyphToken> _tokens;
        private readonly OfficeOpenTypeGlyphPositioning[] _positions;
        private readonly string[] _scripts;
        private readonly string? _language;
        private readonly int _start, _end, _scriptList, _featureList, _lookupList;
        private readonly PositioningWorkBudget _budget;
        private readonly bool _rejectMarkAdjustments;
        private readonly OfficeOpenTypeReader _reader;
        private readonly bool _kerning, _cursive, _distances;
        private static readonly string[] PositioningFeatures = { "kern", "dist", "curs" };
        private static readonly string[] MarkPositioningFeatures = { "kern", "dist", "curs", "abvm", "blwm", "mark", "mkmk" };
        // Mark attachment runs as its own stage. A placement-only adjustment to a mark adds
        // to its anchor when the attaching lookup precedes the adjusting lookup in LookupList
        // order; an attachment that follows replaces the earlier placement.
        private readonly OfficeOpenTypeMarkAttachment[]? _attachments;
        private readonly OfficeOpenTypeMarkPositioning? _marks;
        private readonly OfficeTextFeatureSettings? _markSettings;
        private readonly bool _attachesAllMarks;
        private int _currentLookup = -1;
        private readonly IReadOnlyList<bool>? _rightToLeft;
        private int[]? _cursiveChain;

        internal LogicalPositioningRun(OfficeOpenTypeKerning owner, OfficeOpenTypeReader reader,
            OfficeOpenTypeGlyphFilter filter, IReadOnlyList<OfficeOpenTypeSubstitution.GlyphToken> tokens,
            string? language, CancellationToken cancellationToken, OfficeOpenTypeGlyphPositioning[] positions,
            bool rejectMarkAdjustments, OfficeOpenTypePositioningOptions? options) {
            _owner = owner; _filter = filter; _tokens = tokens; _language = language; _positions = positions;
            _rejectMarkAdjustments = rejectMarkAdjustments; _reader = reader;
            _kerning = options?.Kerning ?? true; _cursive = options?.Cursive ?? false; _rightToLeft = options?.RightToLeft;
            _distances = options?.Distances ?? false;
            _attachments = options?.Attachments;
            _markSettings = options?.MarkSettings;
            _attachesAllMarks = options?.AttachesAllMarks ?? false;
            if (_attachments != null && _attachments.Length != tokens.Count)
                throw new ArgumentException("Mark attachments must match the glyph run.", nameof(options));
            _scripts = ResolveScripts(tokens, _markSettings != null);
            if (!reader.TryGetTable("GPOS", out _start, out int length)) {
                _start = _end = -1;
                _budget = new PositioningWorkBudget(cancellationToken);
                return;
            }
            _end = checked(_start + length);
            if (_markSettings != null)
                _marks = new OfficeOpenTypeMarkPositioning(owner._data, reader, filter, cancellationToken);
            _budget = new PositioningWorkBudget(cancellationToken, _start, _end);
            Ensure(_start, 10);
            if (_start != owner._gpos || U16(_start) != 1 || U16(_start + 2) > 1)
                throw new InvalidDataException("Unsupported GPOS header.");
            if (U16(_start + 2) == 1) {
                Ensure(_start, 14);
                if (U32(_start + 10) != 0)
                    throw new InvalidDataException("GPOS feature variations require a variable-layout provider.");
            }
            _scriptList = Relative(_start, U16(_start + 4), 2);
            _featureList = Relative(_start, U16(_start + 6), 2);
            _lookupList = Relative(_start, U16(_start + 8), 2);
            ValidateSelectionTables();
        }

        internal void Apply() {
            var byScript = new Dictionary<string, HashSet<ushort>>(StringComparer.Ordinal);
            var active = new SortedDictionary<ushort, HashSet<string>>();
            foreach (string script in new HashSet<string>(_scripts, StringComparer.Ordinal)) {
                var selected = new HashSet<ushort>();
                if (_start >= 0) {
                    // Kerning, distances and cursive attachment share one GPOS stage, so
                    // their lookups run in LookupList order.
                    bool managed = AttachesMarks(script);
                    string[] features = managed ? MarkPositioningFeatures : PositioningFeatures;
                    if (managed) ValidateManagedFeatures(script, features);
                    foreach (string feature in features) {
                        bool enabled = feature switch {
                            "kern" => _kerning,
                            "dist" => _distances,
                            "curs" => _cursive,
                            _ => !_markSettings!.TryGetValue(feature, out int value) || value != 0
                        };
                        if (!enabled) continue;
                        foreach (ushort lookup in _owner.GposFeatureLookupIndexes(_scriptList, _featureList,
                            feature, script, _budget, _language)) {
                            if (lookup >= U16(_lookupList)) throw new InvalidDataException("Invalid GPOS lookup index.");
                            if (feature == "kern") selected.Add(lookup);
                            if (!active.TryGetValue(lookup, out HashSet<string>? scripts)) {
                                scripts = new HashSet<string>(StringComparer.Ordinal); active.Add(lookup, scripts);
                            }
                            scripts.Add(script);
                        }
                    }
                }
                byScript.Add(script, selected);
            }
            foreach (KeyValuePair<ushort, HashSet<string>> lookup in active) {
                _currentLookup = lookup.Key;
                for (int index = 0; index < _tokens.Count;) {
                    _budget.Charge();
                    if (!lookup.Value.Contains(_scripts[index])) { index++; continue; }
                    bool matched = ApplyLookup(lookup.Key, index, _tokens.Count - 1, 0, out int next);
                    index = matched ? Math.Max(index + 1, next) : index + 1;
                }
            }
            PropagateCursiveOffsets();
            for (int index = 0; _kerning && index + 1 < _tokens.Count; index++) {
                _budget.Charge();
                // A selected GPOS kern feature supersedes the legacy table even when a
                // particular pair has no adjustment. Both tables must not kern it twice.
                if (byScript[_scripts[index]].Count != 0 || IsRunBoundary(index, index + 1)) continue;
                int value = _owner.KernPairAdjustment((ushort)_tokens[index].GlyphId,
                    (ushort)_tokens[index + 1].GlyphId, _budget);
                AddPosition(index, 0, value, 0, 0);
            }
        }

        // Attachments and pair positioning currently have separate owners. An
        // adjustment to a mark cannot be reordered across attachment lookups or
        // zeroed without changing glyph geometry. Reject each record before
        // aggregation, so later opposing values cannot conceal that composition.
        private void AddPosition(int index, int x, int advanceX, int y, int advanceY) {
            if (_rejectMarkAdjustments && (x != 0 || y != 0 || advanceX != 0 || advanceY != 0)) {
                OfficeOpenTypeSubstitution.GlyphToken token = _tokens[index];
                if (OfficeManagedTextShaper.IsNonPaintingControl(token.Scalar))
                    throw new InvalidDataException("GPOS adjustment of a non-painting control is unsupported.");
                bool managed = OfficeSoutheastAsianProfiles.UsesManagedPositioning(_scripts[index]);
                if (!managed && _filter.IsMark(token, _budget.Charge)) {
                    // Marks of these scripts take no advance, whatever the lookups in the same pass add to it.
                    if (_attachesAllMarks) advanceX = advanceY = 0;
                    if (advanceX != 0 || advanceY != 0 || _attachments == null)
                        throw new InvalidDataException("GPOS mark adjustment and attachment composition is unsupported.");
                    if (!_attachesAllMarks && _attachments[index].AttachmentLookup > _currentLookup) return;
                }
            }
            _positions[index] = _positions[index].Add(x, advanceX, y, advanceY);
        }

        private bool AttachesMarks(string script) => _marks != null && _attachments != null
            && (_attachesAllMarks || OfficeSoutheastAsianProfiles.UsesManagedPositioning(script));

        private void ValidateManagedFeatures(string script, string[] supported) {
            int scriptTable = _owner.FindPositioningScript(_scriptList, script, _budget);
            if (scriptTable < 0) return;
            int language = _owner.FindPositioningLanguageSystem(scriptTable, _language, _budget);
            if (language < 0) return;
            int required = U16(language + 2);
            int count = U16(language + 4);
            for (int index = -1; index < count; index++) {
                _budget.Charge();
                int feature = index < 0 ? required : U16(language + 6 + index * 2);
                if (feature == ushort.MaxValue) continue;
                int record = _featureList + 2 + feature * 6;
                Ensure(record, 6);
                string tag = new(new[] { (char)_owner._data[record], (char)_owner._data[record + 1],
                    (char)_owner._data[record + 2], (char)_owner._data[record + 3] });
                bool authored = _markSettings!.TryGetValue(tag, out int value);
                if (feature == required && ((authored && value == 0) || Array.IndexOf(supported, tag) < 0) ||
                    authored && value > 0 && Array.IndexOf(supported, tag) < 0)
                    throw new InvalidDataException("A selected managed GPOS feature cannot preserve its positioning contract.");
            }
        }

        private static string[] ResolveScripts(IReadOnlyList<OfficeOpenTypeSubstitution.GlyphToken> tokens, bool managedPositioning) {
            var result = new string[tokens.Count];
            string previous = "DFLT";
            for (int index = 0; index < tokens.Count; index++) {
                if ((uint)tokens[index].GlyphId > ushort.MaxValue)
                    throw new InvalidDataException("OpenType glyph is out of range.");
                int scalar = tokens[index].Scalar;
                string script = managedPositioning
                    ? OfficeSoutheastAsianProfiles.ScriptTag(scalar) ?? (OfficeIndicProfiles.IsSharedIndic(scalar)
                        ? "DFLT" : OfficeIndicProfiles.ScriptTag(scalar) ?? ScriptTagForScalar(scalar))
                    : ScriptTagForScalar(scalar);
                if (OfficeTextElements.IsSharedArabicPunctuation(scalar)) script = "DFLT";
                // A mark takes the script of the letter before it, as its attachment does, unless its script has marks of its own.
                bool mark = OfficeOpenTypeGlyphFilter.IsUnicodeMark(scalar);
                if (script != "DFLT" && (!mark || previous == "DFLT" || OfficeSoutheastAsianProfiles.UsesManagedPositioning(script)
                    || OfficeIndicProfiles.ScriptTag(scalar) != null)) previous = script;
                result[index] = mark ? previous : script;
            }
            string following = "DFLT";
            for (int index = tokens.Count - 1; index >= 0; index--) {
                if (result[index] != "DFLT") following = result[index];
                else if (OfficeOpenTypeGlyphFilter.IsUnicodeMark(tokens[index].Scalar)) result[index] = following;
            }
            // Common characters continue the script before them, as substitution does; leading ones take the next script.
            previous = following;
            for (int index = 0; index < result.Length; index++) {
                if (result[index] == "DFLT") result[index] = previous;
                else previous = result[index];
            }
            return result;
        }

        private void ValidateSelectionTables() {
            int scripts = Count(_scriptList, 6), features = Count(_featureList, 6);
            Count(_lookupList, 2);
            for (int index = 0; index < scripts; index++) {
                _budget.Charge();
                int script = Relative(_scriptList, U16(_scriptList + 6 + index * 6), 4);
                int languages = U16(script + 2);
                if (languages > MaximumRecords) throw new InvalidDataException("GPOS language limit exceeded.");
                Ensure(script + 4, checked(languages * 6));
                if (U16(script) != 0) ValidateLanguageSystem(Relative(script, U16(script), 6));
                for (int language = 0; language < languages; language++) {
                    _budget.Charge();
                    ValidateLanguageSystem(Relative(script, U16(script + 8 + language * 6), 6));
                }
            }
            for (int index = 0; index < features; index++) {
                _budget.Charge();
                int feature = Relative(_featureList, U16(_featureList + 6 + index * 6), 4);
                int count = U16(feature + 2);
                if (count > MaximumRecords) throw new InvalidDataException("GPOS feature limit exceeded.");
                Ensure(feature + 4, checked(count * 2));
            }
        }

        private void ValidateLanguageSystem(int language) {
            int count = U16(language + 4);
            if (count > MaximumRecords) throw new InvalidDataException("GPOS language feature limit exceeded.");
            Ensure(language + 6, checked(count * 2));
        }

        private int Count(int table, int stride) {
            int count = U16(table);
            if (count > MaximumRecords) throw new InvalidDataException("GPOS record limit exceeded.");
            Ensure(table + 2, checked(count * stride)); return count;
        }
        private int Relative(int table, uint relative, int size) {
            if (relative == 0 || relative > int.MaxValue) throw new InvalidDataException("Invalid GPOS offset.");
            int result = checked(table + (int)relative); Ensure(result, size); return result;
        }
        private void Ensure(int offset, int size) {
            if (!_owner.InPositioningBounds(offset, size, _budget)) throw new InvalidDataException("Truncated GPOS data.");
        }
        private ushort U16(int offset) { Ensure(offset, 2); return _owner.ReadUInt16(offset); }
        private uint U32(int offset) { Ensure(offset, 4); return _owner.ReadUInt32(offset); }
    }
}
