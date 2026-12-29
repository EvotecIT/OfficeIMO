namespace OfficeIMO.Drawing;

public sealed partial class OfficeFontFaceCollection {
    internal const int MaximumInstalledCffCandidates = 32;
    private readonly Dictionary<string, List<OfficeFontFace>> _installedCffSources = new(StringComparer.Ordinal);
    // The outcome for a requested name, valid while the same candidate files are offered.
    private readonly Dictionary<(string Key, OfficeFontFaceDescriptor Requested), (List<string> Candidates, OfficeFontFace Face)> _installedCffSelections = new();

    // The same bounded source reader and scoped decoder used by mathematical fonts
    // also serve ordinary CFF families. Paths and metadata remain discovery hints.
    internal bool TryAddInstalledCffFamily(string family, OfficeFontFaceDescriptor requested,
        IEnumerable<string> paths, int maximumDecodedBytes, long maximumSourceBytes,
        CancellationToken cancellationToken, out int decodedBytes, out string? error) {
        decodedBytes = 0;
        error = null;
        cancellationToken.ThrowIfCancellationRequested();
        string key = OfficeFontNameMetadata.FamilyKey(family);
        var visited = new HashSet<string>(StringComparer.Ordinal);
        var candidates = new List<string>();
        foreach (string path in paths) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!visited.Add(path)) continue;
            if (candidates.Count >= MaximumInstalledCffCandidates) break;
            candidates.Add(path);
        }
        bool nativeSelection = FontProgramProvider == null && FontVariationResolver == null;
        var selectionKey = (key, requested);
        if (nativeSelection && _installedCffSelections.TryGetValue(selectionKey, out var selection)
            && selection.Candidates.SequenceEqual(candidates, StringComparer.Ordinal)) {
            RegisterInstalledCffAlias(family, selection.Face);
            return true;
        }
        OfficeFontFace? exactRelative = null;
        if (nativeSelection) foreach (string path in candidates) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFontFace? previous = null;
            // Only an exact face of the family itself can win without comparing the other candidates.
            // A prior fallback may lose when another alias or candidate set is used.
            if (_installedCffSources.TryGetValue(path, out var retainedFaces))
                previous = retainedFaces.Find(face => face.Descriptor == requested);
            if (previous == null) continue;
            if (OfficeFontNameMetadata.MatchesFamily(previous.DataSnapshot, key, cancellationToken, ownNameOnly: true)) {
                RegisterInstalledCffAlias(family, previous);
                return true;
            }
            if (exactRelative == null && OfficeFontNameMetadata.MatchesFamily(previous.DataSnapshot, key, cancellationToken))
                exactRelative = previous;
        }
        string? selectedPath = null;
        byte[]? selectedData = null;
        OfficeFontFaceDescriptor selectedDescriptor = default;
        bool selectedVariable = false, selectedOwnName = false;
        foreach (string path in candidates) {
            cancellationToken.ThrowIfCancellationRequested();
            _installedCffSources.TryGetValue(path, out List<OfficeFontFace>? retained);
            if (!(nativeSelection && retained != null
                ? OfficeFontNameMetadata.MatchesFamily(retained[0].DataSnapshot, key, cancellationToken)
                : OfficeFontNameMetadata.ReadFamilyKeys(path, cancellationToken).Contains(key))) continue;
            byte[]? data = nativeSelection && retained != null ? retained[0].DataSnapshot
                : ReadInstalledCffFont(path, maximumDecodedBytes, maximumSourceBytes, cancellationToken, out error);
            if (data == null) {
                if (error == null) continue;
                if (exactRelative == null) return false;
                // The budget has no room to compare the other files, and this loaded face already has the requested attributes.
                error = null;
                RegisterInstalledCffAlias(family, exactRelative);
                return true;
            }
            // A cache update can replace a file after the discovery probe. Only
            // the immutable bytes accepted by the loader can establish identity.
            if (!OfficeFontNameMetadata.MatchesFamily(data, key, cancellationToken)) continue;
            OfficeOpenTypeReader? reader = OfficeOpenTypeReader.TryCreate(data);
            if (reader == null || !reader.TryGetTable("CFF ", out _, out _) && !reader.TryGetTable("CFF2", out _, out _)) continue;
            bool variable = reader.TryGetTable("fvar", out _, out _);
            OfficeFontFaceDescriptor descriptor = reader.ReadFaceDescriptor();
            if (variable) descriptor = new OfficeFontFaceDescriptor(requested.Weight, descriptor.StretchPercent, descriptor.Slant);
            // Between equal faces the family itself wins over a relative that shares its typographic family name.
            bool ownName = OfficeFontNameMetadata.MatchesFamily(data, key, cancellationToken, ownNameOnly: true);
            if (selectedData != null) {
                int comparison = OfficeFontFaceMatcher.Compare(descriptor, selectedDescriptor, requested);
                if (comparison > 0 || comparison == 0 && (selectedOwnName || !ownName)) continue;
            }
            selectedPath = path;
            selectedData = data;
            selectedDescriptor = descriptor;
            selectedVariable = variable;
            selectedOwnName = ownName;
        }
        if (selectedData == null || selectedPath == null) return false;
        string resource = selectedDescriptor == OfficeFontFaceDescriptor.Regular ? family
            : CreateResourceFamilyName(family, selectedDescriptor, OfficeFontUnicodeRangeSet.All);
        if (nativeSelection && _installedCffSources.TryGetValue(selectedPath, out List<OfficeFontFace>? faces)) {
            OfficeFontFace? registered = faces.Find(face => face.Descriptor == selectedDescriptor);
            if (registered != null) {
                RegisterInstalledCffAlias(family, registered);
                _installedCffSelections[selectionKey] = (candidates, registered);
                return true;
            }
        }
        if (!TryAddCore(family, selectedData, selectedDescriptor.ToStyle(), selectedDescriptor,
                OfficeFontUnicodeRangeSet.All, resource, maximumDecodedBytes, out decodedBytes, out error,
                applyDescriptorAxes: selectedVariable)) return false;
        cancellationToken.ThrowIfCancellationRequested();
        if (nativeSelection) {
            if (!_installedCffSources.TryGetValue(selectedPath, out List<OfficeFontFace>? retained))
                _installedCffSources[selectedPath] = retained = new List<OfficeFontFace>();
            OfficeFontFace registered = _faces.FindLast(face => face.FamilyName == family && face.ResourceFamilyName == resource)!;
            retained.Add(registered);
            _installedCffSelections[selectionKey] = (candidates, registered);
        }
        return true;
    }

    private OfficeFontFace RegisterInstalledCffAlias(string family, OfficeFontFace registered) {
        string resource = registered.Descriptor == OfficeFontFaceDescriptor.Regular ? family
            : CreateResourceFamilyName(family, registered.Descriptor, registered.UnicodeRanges);
        OfficeFontFace alias = registered.CreateAlias(family, resource);
        int index = _faces.FindLastIndex(face => face.FamilyName == family && face.ResourceFamilyName == resource);
        if (index >= 0) FacesToChange[index] = alias;
        else FacesToChange.Add(alias);
        return alias;
    }

}
