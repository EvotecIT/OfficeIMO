namespace OfficeIMO.Drawing;

internal sealed partial class OfficeOpenTypeSubsetter {
    // Registered features that a shaper applies only when the text asks for them. Browsers apply rand by themselves.
    private static readonly HashSet<string> OptionalFeatures = new HashSet<string>(StringComparer.Ordinal) {
        "aalt", "afrc", "c2pc", "c2sc", "cswh", "dlig", "expt", "fwid", "halt", "hist", "hkna", "hlig", "hojo", "hwid", "ital",
        "jp04", "jp78", "jp83", "jp90", "lnum", "mgrk", "nalt", "nlck", "onum", "ordn", "ornm", "palt", "pcap", "pkna", "pnum",
        "pwid", "qwid", "ruby", "salt", "sinf", "smcp", "smpl", "subs", "sups", "swsh", "titl", "tnam", "tnum", "trad",
        "twid", "unic", "valt", "vhal", "vkna", "vpal", "zero", "dtls", "flac", "ssty"
    };

    /// <summary>
    /// Adds every glyph that substitutions can make from the glyphs already kept, for all scripts and languages.
    /// The context of a contextual rule is not checked, so a few glyphs more than necessary can stay.
    /// </summary>
    private void AddSubstitutedGlyphs(bool optionalFeatures, bool fractions) {
        byte[] gsub = Table("GSUB");
        int lookupList = UInt16(gsub, 8);
        int lookupCount = UInt16(gsub, lookupList);
        var lookups = new SortedSet<int>(FindFeatureLookups(gsub, optionalFeatures, fractions));
        var tables = new List<(int Type, int Table)>();
        var pending = new Queue<int>(lookups);
        while (pending.Count > 0) {
            int index = pending.Dequeue();
            if (index >= lookupCount) continue;
            int lookup = lookupList + UInt16(gsub, lookupList + 2 + index * 2);
            int type = UInt16(gsub, lookup);
            for (int subtable = 0, count = UInt16(gsub, lookup + 4); subtable < count; subtable++) {
                Work();
                int table = lookup + UInt16(gsub, lookup + 6 + subtable * 2);
                int actualType = type;
                if (type == 7) {
                    actualType = UInt16(gsub, table + 2);
                    table = checked(table + Offset32(gsub, table + 4));
                }
                if (actualType is 5 or 6) {
                    foreach (int nested in ReadNestedLookups(gsub, table, actualType == 6)) {
                        if (lookups.Add(nested)) pending.Enqueue(nested);
                    }
                } else {
                    tables.Add((actualType, table));
                }
            }
        }
        for (int before = -1; before != _glyphs.Count;) {
            before = _glyphs.Count;
            foreach ((int type, int table) in tables) {
                Work();
                AddSubstitutes(gsub, type, table);
            }
        }
        _glyphs.RemoveWhere(glyph => glyph >= _reader.GlyphCount);
    }

    private IEnumerable<int> FindFeatureLookups(byte[] gsub, bool optionalFeatures, bool fractions) {
        int featureList = UInt16(gsub, 6);
        int featureCount = UInt16(gsub, featureList);
        HashSet<int> required = ReadRequiredFeatures(gsub);
        bool Applies(int feature) {
            if (optionalFeatures || required.Contains(feature)) return true;
            string tag = System.Text.Encoding.ASCII.GetString(gsub, featureList + 2 + feature * 6, 4);
            if (tag is "frac" or "numr" or "dnom") return fractions;
            // Stylistic sets and character variants are numbered.
            return !OptionalFeatures.Contains(tag) &&
                !((tag.StartsWith("ss", StringComparison.Ordinal) || tag.StartsWith("cv", StringComparison.Ordinal)) && char.IsDigit(tag[2]) && char.IsDigit(tag[3]));
        }
        for (int feature = 0; feature < featureCount; feature++) {
            Work();
            if (!Applies(feature)) continue;
            foreach (int lookup in ReadFeature(featureList + UInt16(gsub, featureList + 2 + feature * 6 + 4))) yield return lookup;
        }
        // Variable fonts can replace a feature in part of their design space.
        int variations = UInt16(gsub, 2) >= 1 ? Offset32(gsub, 10) : 0;
        if (variations == 0) yield break;
        for (int record = 0, records = Offset32(gsub, variations + 4); record < records; record++) {
            Work();
            int relative = Offset32(gsub, variations + 8 + record * 8 + 4);
            if (relative == 0) continue;
            int substitution = checked(variations + relative);
            for (int index = 0, count = UInt16(gsub, substitution + 4); index < count; index++) {
                Work();
                int entry = substitution + 6 + index * 6;
                int feature = UInt16(gsub, entry);
                if (feature >= featureCount || !Applies(feature)) continue;
                foreach (int lookup in ReadFeature(checked(substitution + Offset32(gsub, entry + 2)))) yield return lookup;
            }
        }

        IEnumerable<int> ReadFeature(int feature) {
            for (int index = 0, count = UInt16(gsub, feature + 2); index < count; index++) {
                Work();
                yield return UInt16(gsub, feature + 4 + index * 2);
            }
        }
    }

    // The features that a script or language always applies, whatever their tag.
    private HashSet<int> ReadRequiredFeatures(byte[] gsub) {
        var required = new HashSet<int>();
        int scriptList = UInt16(gsub, 4);
        if (scriptList == 0) return required;
        for (int index = 0, scripts = UInt16(gsub, scriptList); index < scripts; index++) {
            int script = scriptList + UInt16(gsub, scriptList + 2 + index * 6 + 4);
            AddRequired(script, UInt16(gsub, script));
            for (int language = 0, languages = UInt16(gsub, script + 2); language < languages; language++)
                AddRequired(script, UInt16(gsub, script + 4 + language * 6 + 4));
        }
        return required;

        void AddRequired(int script, int language) {
            Work();
            // 0xFFFF means that the language has no required feature, and no feature has that index.
            if (language != 0) required.Add(UInt16(gsub, script + language + 2));
        }
    }

    // The lookups that contextual rules (types 5 and 6) apply to the text they match.
    private IEnumerable<int> ReadNestedLookups(byte[] gsub, int table, bool chained) {
        int format = UInt16(gsub, table);
        if (format == 3) {
            int cursor = table + 2;
            int records;
            if (chained) {
                for (int sequence = 0; sequence < 3; sequence++) cursor += 2 + UInt16(gsub, cursor) * 2;
                records = UInt16(gsub, cursor);
                cursor += 2;
            } else {
                records = UInt16(gsub, cursor + 2);
                cursor += 4 + UInt16(gsub, cursor) * 2;
            }
            for (int record = 0; record < records; record++) {
                Work();
                yield return UInt16(gsub, cursor + record * 4 + 2);
            }
            yield break;
        }
        if (format is not (1 or 2)) throw new NotSupportedException("The font uses an unknown contextual substitution.");
        int setsAt = table + (format == 1 ? 4 : chained ? 10 : 6);
        for (int set = 0, sets = UInt16(gsub, setsAt); set < sets; set++) {
            Work();
            int relative = UInt16(gsub, setsAt + 2 + set * 2);
            if (relative == 0) continue;
            int ruleSet = table + relative;
            for (int rule = 0, rules = UInt16(gsub, ruleSet); rule < rules; rule++) {
                Work();
                int cursor = ruleSet + UInt16(gsub, ruleSet + 2 + rule * 2);
                int records;
                if (chained) {
                    cursor += 2 + UInt16(gsub, cursor) * 2;
                    // The input count includes the first glyph, which the coverage lists.
                    cursor += 2 + Math.Max(0, UInt16(gsub, cursor) - 1) * 2;
                    cursor += 2 + UInt16(gsub, cursor) * 2;
                    records = UInt16(gsub, cursor);
                    cursor += 2;
                } else {
                    records = UInt16(gsub, cursor + 2);
                    cursor += 4 + Math.Max(0, UInt16(gsub, cursor) - 1) * 2;
                }
                for (int record = 0; record < records; record++) {
                    Work();
                    yield return UInt16(gsub, cursor + record * 4 + 2);
                }
            }
        }
    }

    private void AddSubstitutes(byte[] gsub, int type, int table) {
        int format = UInt16(gsub, table);
        int coverage = table + UInt16(gsub, table + 2);
        // Results are added after reading, because the coverage is matched against the same set.
        var added = new List<int>();
        if (type == 1 && format == 1) {
            foreach ((int glyph, _) in ReadCoverage(gsub, coverage)) added.Add((glyph + UInt16(gsub, table + 4)) & 0xFFFF);
        } else if (type == 1 && format == 2) {
            foreach ((_, int index) in ReadCoverage(gsub, coverage)) {
                if (index < UInt16(gsub, table + 4)) added.Add(UInt16(gsub, table + 6 + index * 2));
            }
        } else if (type is 2 or 3 && format == 1) {
            foreach ((_, int index) in ReadCoverage(gsub, coverage)) {
                if (index >= UInt16(gsub, table + 4)) continue;
                int sequence = table + UInt16(gsub, table + 6 + index * 2);
                for (int item = 0, count = UInt16(gsub, sequence); item < count; item++) {
                    Work();
                    added.Add(UInt16(gsub, sequence + 2 + item * 2));
                }
            }
        } else if (type == 4 && format == 1) {
            foreach ((_, int index) in ReadCoverage(gsub, coverage)) {
                if (index >= UInt16(gsub, table + 4)) continue;
                int set = table + UInt16(gsub, table + 6 + index * 2);
                for (int item = 0, count = UInt16(gsub, set); item < count; item++) {
                    Work();
                    int ligature = set + UInt16(gsub, set + 2 + item * 2);
                    int components = UInt16(gsub, ligature + 2);
                    int component = 1;
                    while (component < components && _glyphs.Contains(UInt16(gsub, ligature + 2 + component * 2))) {
                        Work();
                        component++;
                    }
                    if (component >= components) added.Add(UInt16(gsub, ligature));
                }
            }
        } else if (type == 8 && format == 1) {
            int cursor = table + 4;
            for (int sequence = 0; sequence < 2; sequence++) cursor += 2 + UInt16(gsub, cursor) * 2;
            foreach ((_, int index) in ReadCoverage(gsub, coverage)) {
                if (index < UInt16(gsub, cursor)) added.Add(UInt16(gsub, cursor + 2 + index * 2));
            }
        } else {
            throw new NotSupportedException("The font uses an unknown substitution.");
        }
        _glyphs.UnionWith(added);
    }

    // The kept glyphs that a coverage table lists, with their coverage index.
    private IEnumerable<(int Glyph, int Index)> ReadCoverage(byte[] data, int coverage) {
        int format = UInt16(data, coverage), count = UInt16(data, coverage + 2);
        if (format == 1) {
            for (int index = 0; index < count; index++) {
                Work();
                int glyph = UInt16(data, coverage + 4 + index * 2);
                if (_glyphs.Contains(glyph)) yield return (glyph, index);
            }
        } else if (format == 2) {
            for (int range = 0; range < count; range++) {
                int record = coverage + 4 + range * 6;
                int start = UInt16(data, record), end = UInt16(data, record + 2), first = UInt16(data, record + 4);
                Work(1 + Math.Max(0, end - start));
                for (int glyph = start; glyph <= end; glyph++) {
                    if (_glyphs.Contains(glyph)) yield return (glyph, first + glyph - start);
                }
            }
        } else {
            throw new NotSupportedException("The font uses an unknown coverage table.");
        }
    }
}
