using System.Collections.Concurrent;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeFontFaceCollection {
    // Layout, conversion and PDF output ask the same question for every text fragment.
    // These answers depend only on the registered faces, so they live until the next change.
    private const int MaximumCachedSelections = 4096;
    private const int MaximumCachedPlanLength = 1024;

    private SelectionCache? _selections;

    private List<OfficeFontFace> FacesToChange {
        get {
            Volatile.Write(ref _selections, null);
            return _faces;
        }
    }

    private List<string> FallbackFamiliesToChange {
        get {
            Volatile.Write(ref _selections, null);
            return _fallbackFamilies;
        }
    }

    private SelectionCache Selections {
        get {
            SelectionCache? current = Volatile.Read(ref _selections);
            if (current != null) return current;
            var created = new SelectionCache();
            return Interlocked.CompareExchange(ref _selections, created, null) ?? created;
        }
    }

    /// <summary>
    /// Identifies the registered faces and fallback families that selection answers depend on.
    /// A different instance is returned after any change, so consumers can key their own memos on it.
    /// </summary>
    internal object SelectionGeneration => Selections;

    /// <summary>
    /// Reports whether any registered face can serve the family list and descriptor. Without one,
    /// <see cref="PlanFallbackRuns(string?, string?, OfficeFontFaceDescriptor)"/> keeps the requested
    /// families and <see cref="TryResolveFaceForText(string, string, out OfficeFontFace, OfficeFontFaceDescriptor, double?)"/>
    /// resolves no text.
    /// </summary>
    internal bool HasSelectableFaces(string? familyNames, OfficeFontFaceDescriptor descriptor) =>
        _faces.Count > 0 && GetFallbackSelection(familyNames?.Trim() ?? string.Empty, descriptor).Candidates.Count > 0;

    /// <summary>Shares bounded family parsing with internal rendering consumers that only read the result.</summary>
    internal IReadOnlyList<string> GetParsedFamilyNames(string? familyNames) =>
        string.IsNullOrEmpty(familyNames) ? Array.Empty<string>() : ParseFamilies(familyNames!);

    private string[] ParseFamilies(string familyNames) {
        OfficeBoundedCache<string, string[]> cache = Selections.ParsedFamilies;
        if (cache.TryGetValue(familyNames, out string[]? parsed)) return parsed;
        parsed = OfficeFontFamilyParser.Parse(familyNames).ToArray();
        cache.TryAdd(familyNames, parsed);
        return parsed;
    }

    private FallbackSelection GetFallbackSelection(string familyNames, OfficeFontFaceDescriptor descriptor) {
        SelectionCache selections = Selections;
        // A document uses few font styles, so most questions repeat one of the last answers and need no hash of the list.
        ref RecentFallback? recent = ref selections.RecentFallbacks[(descriptor.Weight / 100 + (int)descriptor.Slant + familyNames.Length)
            & SelectionCache.RecentFallbackMask];
        RecentFallback? last = Volatile.Read(ref recent);
        if (last != null && last.Descriptor.Equals(descriptor) && string.Equals(last.FamilyNames, familyNames, StringComparison.Ordinal)) return last.Selection;
        OfficeBoundedCache<(string, OfficeFontFaceDescriptor), FallbackSelection> cache = selections.Fallbacks;
        (string, OfficeFontFaceDescriptor) key = (familyNames, descriptor);
        if (!cache.TryGetValue(key, out FallbackSelection? selection)) {
            selection = new FallbackSelection(ResolveFallbackCandidates(familyNames, descriptor), ParseFamilies(familyNames));
            cache.TryAdd(key, selection);
        }
        Volatile.Write(ref recent, new RecentFallback(familyNames, descriptor, selection));
        return selection;
    }

    private sealed class RecentFallback {
        internal RecentFallback(string familyNames, OfficeFontFaceDescriptor descriptor, FallbackSelection selection) {
            FamilyNames = familyNames;
            Descriptor = descriptor;
            Selection = selection;
        }

        internal string FamilyNames { get; }
        internal OfficeFontFaceDescriptor Descriptor { get; }
        internal FallbackSelection Selection { get; }
    }

    private sealed class SelectionCache {
        internal const int RecentFallbackMask = 7;
        internal readonly RecentFallback?[] RecentFallbacks = new RecentFallback?[RecentFallbackMask + 1];
        internal readonly OfficeBoundedCache<string, string[]> ParsedFamilies =
            new OfficeBoundedCache<string, string[]>(MaximumCachedSelections, StringComparer.Ordinal);
        internal readonly OfficeBoundedCache<(string, OfficeFontFaceDescriptor), (OfficeFontFace Face, int RegistrationIndex)[]> FamilyCandidates =
            new OfficeBoundedCache<(string, OfficeFontFaceDescriptor), (OfficeFontFace Face, int RegistrationIndex)[]>(MaximumCachedSelections);
        internal readonly OfficeBoundedCache<(string, OfficeFontFaceDescriptor), FallbackSelection> Fallbacks =
            new OfficeBoundedCache<(string, OfficeFontFaceDescriptor), FallbackSelection>(MaximumCachedSelections);
    }

    /// <summary>The ordered candidates for one family list and descriptor, with their resolved answers.</summary>
    private sealed class FallbackSelection {
        internal FallbackSelection(IReadOnlyList<OfficeFontFace> candidates, string[] requestedFamilies) {
            Candidates = candidates;
            ExplicitlySelectedFaces = new HashSet<string>(requestedFamilies, StringComparer.OrdinalIgnoreCase);
            ResolvedFamilyNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < candidates.Count; index++) ResolvedFamilyNames.Add(candidates[index].ResourceFamilyName);
        }

        internal IReadOnlyList<OfficeFontFace> Candidates { get; }
        internal HashSet<string> ExplicitlySelectedFaces { get; }
        internal HashSet<string> ResolvedFamilyNames { get; }
        internal OfficeBoundedCache<string, (string Family, OfficeFontFace? Face)> Elements { get; } =
            new OfficeBoundedCache<string, (string Family, OfficeFontFace? Face)>(MaximumCachedSelections, StringComparer.Ordinal);
        internal OfficeBoundedCache<string, IReadOnlyList<OfficeFontFallbackRun>> Plans { get; } =
            new OfficeBoundedCache<string, IReadOnlyList<OfficeFontFallbackRun>>(MaximumCachedSelections, StringComparer.Ordinal);
        internal OfficeBoundedCache<string, OfficeFontFace?> FacesForText { get; } =
            new OfficeBoundedCache<string, OfficeFontFace?>(MaximumCachedSelections, StringComparer.Ordinal);
    }
}
