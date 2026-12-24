namespace OfficeIMO.IWork.Internal;

internal static partial class IWorkTextReader {
    private static (int Level, string? Label, string? FontFamily, IWorkListMarkerKind Kind, IWorkListLayout? Layout) ResolveList(IWorkObjectIndex index,
        ulong? identifier, double? paragraphLeftIndentPoints, int? explicitLevel,
        IWorkProjectionBudget projectionBudget,
        Dictionary<(ulong Identifier, double? IndentStartPoints, int? ExplicitLevel), Cached<(int Level, string? Label, string? FontFamily, IWorkListMarkerKind Kind, IWorkListLayout? Layout)>> cache,
        Dictionary<ulong, Cached<ListStyleData>> decodedStyles,
        bool tolerateStyleDepth,
        IWorkSourceReferenceIssueCollector references,
        ref bool complete) {
        if (!identifier.HasValue) return (-1, null, null, IWorkListMarkerKind.None, null);
        var cacheKey = (identifier.Value, paragraphLeftIndentPoints, explicitLevel);
        if (cache.TryGetValue(cacheKey, out Cached<(int Level, string? Label, string? FontFamily, IWorkListMarkerKind Kind, IWorkListLayout? Layout)> cached)) {
            if (!cached.IsComplete) complete = false;
            return cached.Value;
        }
        if (!decodedStyles.TryGetValue(identifier.Value, out Cached<ListStyleData> decoded)) {
            bool decodedCompletely = true;
            var style = new ListStyleData();
            var chain = IWorkStyleReader.ReadChain(index, identifier.Value,
                projectionBudget.MaxTextStyleInheritanceDepth,
                type => type == ListStyleArchive, tolerateStyleDepth, references, ref decodedCompletely);
            for (int styleIndex = chain.Count - 1; styleIndex >= 0; styleIndex--) {
                IWorkWireMessage message = chain[styleIndex].Message;
                ApplyStyleName(message, value => style.Name = value, projectionBudget, chain[styleIndex].Record, references, ref decodedCompletely);
                OverlayList(message, style, projectionBudget,
                    new StylePropertyEvidence(chain[styleIndex].Record, "", references.Declarations),
                    ref decodedCompletely);
            }
            decoded = new Cached<ListStyleData>(style, decodedCompletely);
            decodedStyles.Add(identifier.Value, decoded);
        }
        bool resolvedCompletely = decoded.IsComplete;
        ListStyleData data = decoded.Value;
        int level = explicitLevel ?? ResolveListLevel(data, paragraphLeftIndentPoints, ref resolvedCompletely);
        if (level >= data.LabelTypes.Count) resolvedCompletely = false;
        ulong labelType = level >= 0 && level < data.LabelTypes.Count
            ? data.LabelTypes[level]
            : 0;
        string? selectedLabel = level >= 0 && level < data.Labels.Count
            ? data.Labels[level]
            : null;
        if (labelType == 1) {
            selectedLabel = null;
            resolvedCompletely = false;
            if (data.LabelDeclaration != null) data.LabelEvidence.Record(data.LabelDeclaration, 11,
                IWorkSourceDeclarationIssueKind.UnsupportedField);
        }
        if (labelType == 3) {
            selectedLabel = level >= 0 && level < data.NumberTypes.Count
                ? NumberMarker(data.NumberTypes[level]) : null;
            // Counter recovery separately requires qualified paragraph metadata.
            // The bounded non-tiered decimal profile requires qualified starts,
            // ancestor resets and continuation semantics.
            if (!HasQualifiedDecimalProfile(data, level)) resolvedCompletely = false;
        }
        if (labelType != 0 && selectedLabel == null) resolvedCompletely = false;
        (int Level, string? Label, string? FontFamily, IWorkListMarkerKind Kind, IWorkListLayout? Layout) result = labelType == 0
            || string.Equals(data.Name, "None", StringComparison.OrdinalIgnoreCase)
            ? (-1, null, null, IWorkListMarkerKind.None, null)
            : (level, selectedLabel, data.FontFamily, (IWorkListMarkerKind)labelType, ResolveListLayout(data, level, ref resolvedCompletely));
        cache.Add(cacheKey, new Cached<(int Level, string? Label, string? FontFamily, IWorkListMarkerKind Kind, IWorkListLayout? Layout)>(result, resolvedCompletely));
        if (!resolvedCompletely) complete = false;
        return result;
    }

    // Each repeated field is one level-indexed vector. Removing a rejected entry would
    // assign its readable siblings to different levels, so only valid vectors overlay a parent.
    // Published list styles declare nine levels. Children of one oversized style would each decode it again.
    private const int MaximumListLevels = 64;
    private const int MaximumVarintBytes = 10;

    // Checked before decoding. A packed vector can still hold more levels than the limit, so its values are counted afterwards.
    private static bool HasTooManyLevels(IWorkWireMessage message, int field, bool packed) =>
        message.FieldCount(field) > MaximumListLevels
        || packed && message.EnumerateRepeatedBytes(field).Any(bytes => bytes.Length > MaximumListLevels * MaximumVarintBytes);

    private static void OverlayList(IWorkWireMessage message, ListStyleData data,
        IWorkProjectionBudget projectionBudget, StylePropertyEvidence evidence, ref bool complete) {
        bool typesComplete = !message.HasUnexpectedWireKind(11, IWorkWireKind.Varint, IWorkWireKind.Bytes)
            && !HasTooManyLevels(message, 11, packed: true);
        IReadOnlyList<ulong> types = Array.Empty<ulong>();
        if (typesComplete) {
            try {
                types = message.GetRepeatedUnsigned(11, packed: true);
                typesComplete = types.Count <= MaximumListLevels && types.All(type => type <= 3); // None, image, string, number.
            } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
                typesComplete = false;
            }
        }
        if (!typesComplete) { evidence.Record(message, 11); complete = false; }
        else if (types.Count > 0) {
            data.LabelTypes = types;
            data.LabelDeclaration = message;
            data.LabelEvidence = evidence;
        }

        bool numbersComplete = !message.HasUnexpectedWireKind(15, IWorkWireKind.Varint, IWorkWireKind.Bytes)
            && !HasTooManyLevels(message, 15, packed: true);
        IReadOnlyList<ulong> numbers = Array.Empty<ulong>();
        if (numbersComplete) {
            try {
                numbers = message.GetRepeatedUnsigned(15, packed: true);
                numbersComplete = numbers.Count <= MaximumListLevels && numbers.All(number => number <= 64);
            } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
                numbersComplete = false;
            }
        }
        if (!numbersComplete) { evidence.Record(message, 15); complete = false; }
        else if (numbers.Count > 0) data.NumberTypes = numbers;

        bool tieredComplete = !message.HasUnexpectedWireKind(25, IWorkWireKind.Varint, IWorkWireKind.Bytes)
            && !HasTooManyLevels(message, 25, packed: true);
        IReadOnlyList<ulong> tiered = Array.Empty<ulong>();
        if (tieredComplete) {
            try {
                tiered = message.GetRepeatedUnsigned(25, packed: true);
                tieredComplete = tiered.Count <= MaximumListLevels && tiered.All(value => value <= 1);
            } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
                tieredComplete = false;
            }
        }
        if (!tieredComplete) { evidence.Record(message, 25); complete = false; }
        else if (tiered.Count > 0) data.TieredNumbers = tiered;

        bool labelsComplete = !message.HasUnexpectedWireKind(16, IWorkWireKind.Bytes)
            && !HasTooManyLevels(message, 16, packed: false);
        var labels = new List<string>();
        if (labelsComplete) foreach (byte[] bytes in message.EnumerateRepeatedBytes(16)) {
            if (TryDecodeUtf8(bytes, projectionBudget, out string label)) labels.Add(label);
            else labelsComplete = false;
        }
        if (!labelsComplete) { evidence.Record(message, 16); complete = false; }
        else if (labels.Count > 0) data.Labels = labels;

        bool? clearFont = ReadBoolean(message, 22, evidence, ref complete);
        if (clearFont == true) {
            data.FontFamily = null;
            if (message.HasField(23)) { evidence.Record(message, 23); complete = false; }
        } else if ((!message.HasField(22) || clearFont.HasValue) && message.HasField(23)) {
            // A rejected child font must not silently reuse the parent's marker font.
            data.FontFamily = null;
            if (message.FieldCount(23) != 1
                || message.HasUnexpectedWireKind(23, IWorkWireKind.Bytes)
                || !TryDecodeUtf8(message.GetBytes(23)!, projectionBudget, out string fontFamily)
                || string.IsNullOrWhiteSpace(fontFamily)) {
                evidence.Record(message, 23); complete = false;
            } else data.FontFamily = fontFamily;
        } else if (message.HasField(22) && !clearFont.HasValue) {
            data.FontFamily = null;
        }

        bool indentsComplete = !HasTooManyLevels(message, 13, packed: false);
        IReadOnlyList<float> indents = indentsComplete ? message.GetRepeatedFloat(13) : Array.Empty<float>();
        if (!indentsComplete || message.HasUnexpectedWireKind(13, IWorkWireKind.Fixed32) || indents.Any(indent => !IsFinite(indent))) {
            evidence.Record(message, 13); complete = false;
        } else if (indents.Count > 0) data.LeftIndents = indents;
        OverlayListLayout(message, data, projectionBudget, evidence, ref complete);
    }

    private static int ResolveListLevel(ListStyleData data, double? paragraphLeftIndentPoints,
        ref bool complete) {
        if (data.LabelTypes.Count <= 1 || data.LabelTypes.All(type => type == 0)) return 0;
        if (!paragraphLeftIndentPoints.HasValue
            || data.LeftIndents.Count != data.LabelTypes.Count
            || data.LeftIndents.Any(indent => float.IsNaN(indent) || float.IsInfinity(indent))) {
            complete = false;
            return 0;
        }
        int bestLevel = 0;
        double bestDistance = double.MaxValue;
        for (int level = 0; level < data.LeftIndents.Count; level++) {
            double distance = Math.Abs(data.LeftIndents[level] - paragraphLeftIndentPoints.Value);
            if (distance < bestDistance) {
                bestDistance = distance;
                bestLevel = level;
            }
        }
        if (bestDistance > 0.05d) complete = false;
        return bestLevel;
    }

    // TSWP.ListStyleArchive.NumberType: decimal, upper/lower Roman, upper/lower
    // alphabetic, each in dot, double-parenthesis and right-parenthesis variants.
    // Other scripts and circled numbering remain unassessed.
    private static string? NumberMarker(ulong numberType) => numberType switch {
        0 => "1.", 1 => "(1)", 2 => "1)",
        3 => "I.", 4 => "(I)", 5 => "I)",
        6 => "i.", 7 => "(i)", 8 => "i)",
        9 => "A.", 10 => "(A)", 11 => "A)",
        12 => "a.", 13 => "(a)", 14 => "a)",
        _ => null
    };

    private static bool HasQualifiedDecimalProfile(ListStyleData data, int level) {
        if (level is < 0 or > IWorkDecimalListProfile.MaxLevel || level >= data.LabelTypes.Count
            || level >= data.NumberTypes.Count || level >= data.TieredNumbers.Count) return false;
        ulong numberType = data.NumberTypes[0];
        if (!IWorkDecimalListProfile.IsQualifiedNumberType(numberType)) return false;
        for (int current = 0; current <= level; current++) {
            if (data.LabelTypes[current] != 3 || data.NumberTypes[current] != numberType
                || data.TieredNumbers[current] != 0) return false;
        }
        return true;
    }

    private sealed class ListStyleData {
        internal string? Name;
        internal string? FontFamily;
        internal IWorkWireMessage? LabelDeclaration;
        internal StylePropertyEvidence LabelEvidence;
        internal IReadOnlyList<ulong> LabelTypes = Array.Empty<ulong>();
        internal IReadOnlyList<ulong> NumberTypes = Array.Empty<ulong>();
        internal IReadOnlyList<ulong> TieredNumbers = Array.Empty<ulong>();
        internal IReadOnlyList<string> Labels = Array.Empty<string>();
        internal IReadOnlyList<float> LeftIndents = Array.Empty<float>();
        internal IReadOnlyList<float> TextIndents = Array.Empty<float>();
        internal IReadOnlyList<float> MarkerScales = Array.Empty<float>();
    }

}
