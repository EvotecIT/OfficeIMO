using System.Collections.ObjectModel;

namespace OfficeIMO.Drawing;

/// <summary>
/// Scoped caller-supplied font faces used by drawing measurement, rasterization, and SVG export.
/// Direct TrueType/OpenType, WOFF 1, WOFF 2, CFF/CFF2, and variable-font containers are handled by
/// the first-party engine. An optional provider can override program loading for specialized engines.
/// </summary>
public sealed partial class OfficeFontFaceCollection {
    private readonly List<OfficeFontFace> _faces = new List<OfficeFontFace>();
    private readonly ReadOnlyCollection<OfficeFontFace> _facesView;
    private readonly List<string> _fallbackFamilies = new List<string>();
    private readonly ReadOnlyCollection<string> _fallbackFamiliesView;

    /// <summary>Creates an empty scoped font collection.</summary>
    public OfficeFontFaceCollection() {
        _facesView = new ReadOnlyCollection<OfficeFontFace>(_faces);
        _fallbackFamiliesView = new ReadOnlyCollection<string>(_fallbackFamilies);
    }

    /// <summary>
    /// Optional decoder and outline engine for formats outside the dependency-free core.
    /// The provider reference is retained by collection clones; decoded face programs are immutable.
    /// </summary>
    public IOfficeFontProgramProvider? FontProgramProvider { get; set; }

    /// <summary>
    /// Optional variable-font axis resolver invoked for each accepted face. Values are clamped to
    /// the font-defined axis range; unknown axes and non-finite values fail closed.
    /// </summary>
    public Func<OfficeFontProgramLoadRequest, IReadOnlyDictionary<string, float>?>? FontVariationResolver { get; set; }

    /// <summary>Registered faces in registration order.</summary>
    public IReadOnlyList<OfficeFontFace> Faces => _facesView;

    /// <summary>
    /// Registered fallback families considered after the families requested by a text run.
    /// </summary>
    public IReadOnlyList<string> FallbackFamilies => _fallbackFamiliesView;

    /// <summary>Adds or replaces one family face. Invalid or unsupported font bytes throw.</summary>
    /// <remarks>
    /// A face replaces a registered face with the same family and face attributes. A face with a numeric weight, stretch, or slant
    /// beyond the bold and italic flags, or whose <paramref name="unicodeRanges"/> do not cover all Unicode scalars, is registered under
    /// a deterministic internal resource family, so several such faces can share one family name. Use <see cref="OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle)"/> for bold and italic flags.
    /// </remarks>
    /// <param name="familyName">Family name used by text runs.</param>
    /// <param name="data">Complete TrueType or OpenType font data.</param>
    /// <param name="descriptor">Weight, stretch, and slant of the face; the default is the regular upright face.</param>
    /// <param name="unicodeRanges">Characters the face is used for; null covers all Unicode scalars.</param>
    /// <returns>This collection for fluent configuration.</returns>
    public OfficeFontFaceCollection Add(string familyName, byte[] data, OfficeFontFaceDescriptor descriptor = default,
        OfficeFontUnicodeRangeSet? unicodeRanges = null) {
        if (!TryAdd(familyName, data, descriptor, unicodeRanges)) {
            throw new ArgumentException("The supplied bytes are not a supported TrueType outline font container.", nameof(data));
        }

        return this;
    }

    /// <summary>
    /// Adds another family name for all faces already registered under an existing family.
    /// The alias reuses the immutable decoded font programs without decoding or copying them again.
    /// </summary>
    /// <param name="aliasFamilyName">Additional family name accepted by measurement and export.</param>
    /// <param name="sourceFamilyName">Existing family whose faces and unicode ranges are reused.</param>
    /// <returns>This collection for fluent configuration.</returns>
    public OfficeFontFaceCollection AddAlias(string aliasFamilyName, string sourceFamilyName) {
        ArgumentException.ThrowIfNullOrWhiteSpace(aliasFamilyName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceFamilyName);

        string normalizedAlias = aliasFamilyName.Trim();
        string normalizedSource = sourceFamilyName.Trim();
        var sourceFaces = new List<OfficeFontFace>();
        foreach (OfficeFontFace face in _faces) {
            if (string.Equals(face.FamilyName, normalizedSource, StringComparison.OrdinalIgnoreCase)) {
                sourceFaces.Add(face);
            }
        }
        if (sourceFaces.Count == 0) {
            throw new ArgumentException(
                $"The source font family '{normalizedSource}' is not registered.",
                nameof(sourceFamilyName));
        }
        if (string.Equals(normalizedAlias, normalizedSource, StringComparison.OrdinalIgnoreCase)) {
            return this;
        }

        for (int index = _faces.Count - 1; index >= 0; index--) {
            if (string.Equals(_faces[index].FamilyName, normalizedAlias, StringComparison.OrdinalIgnoreCase)) {
                FacesToChange.RemoveAt(index);
            }
        }
        foreach (OfficeFontFace sourceFace in sourceFaces) {
            string resourceFamilyName = sourceFace.UnicodeRanges.IsAll
                && string.Equals(sourceFace.ResourceFamilyName, sourceFace.FamilyName, StringComparison.OrdinalIgnoreCase)
                ? normalizedAlias
                : CreateResourceFamilyName(normalizedAlias, sourceFace.Descriptor, sourceFace.UnicodeRanges);
            FacesToChange.Add(sourceFace.CreateAlias(normalizedAlias, resourceFamilyName));
        }

        return this;
    }

    /// <summary>
    /// Appends one registered family to the fallback chain used when requested faces do not cover a text element.
    /// </summary>
    /// <param name="familyName">Registered family or resource family name to append.</param>
    /// <returns>This collection for fluent configuration.</returns>
    public OfficeFontFaceCollection AddFallbackFamily(string familyName) {
        ArgumentException.ThrowIfNullOrWhiteSpace(familyName);

        string normalizedFamily = familyName.Trim();
        bool registered = false;
        foreach (OfficeFontFace face in _faces) {
            if (MatchesFamily(face, normalizedFamily)) {
                registered = true;
                break;
            }
        }
        if (!registered) {
            throw new ArgumentException(
                $"The fallback font family '{normalizedFamily}' is not registered.",
                nameof(familyName));
        }

        foreach (string existing in _fallbackFamilies) {
            if (string.Equals(existing, normalizedFamily, StringComparison.OrdinalIgnoreCase)) {
                return this;
            }
        }
        FallbackFamiliesToChange.Add(normalizedFamily);
        return this;
    }

    /// <summary>Attempts to add or replace one family face without throwing for unsupported font data.</summary>
    /// <remarks>Replacement and unicode-range rules are those of <see cref="Add(string, byte[], OfficeFontFaceDescriptor, OfficeFontUnicodeRangeSet)"/>.</remarks>
    /// <param name="familyName">Family name used by text runs.</param>
    /// <param name="data">Complete TrueType or OpenType font data.</param>
    /// <param name="descriptor">Weight, stretch, and slant of the face; the default is the regular upright face.</param>
    /// <param name="unicodeRanges">Characters the face is used for; null covers all Unicode scalars.</param>
    /// <returns><see langword="true"/> when the face was added; <see langword="false"/> for a missing name or unsupported data.</returns>
    public bool TryAdd(
        string? familyName,
        byte[]? data,
        OfficeFontFaceDescriptor descriptor = default,
        OfficeFontUnicodeRangeSet? unicodeRanges = null) {
        OfficeFontUnicodeRangeSet normalizedRanges = unicodeRanges ?? OfficeFontUnicodeRangeSet.All;
        OfficeFontStyle style = descriptor.ToStyle();
        bool styleOnly = descriptor == OfficeFontFaceDescriptor.FromStyle(style);
        // Regular, bold and italic faces covering all characters keep the family as their resource name.
        string? resourceFamilyName = string.IsNullOrWhiteSpace(familyName)
            ? familyName
            : styleOnly && normalizedRanges.IsAll
                ? familyName!.Trim()
                : styleOnly
                    ? CreateResourceFamilyName(familyName!.Trim(), style, normalizedRanges)
                    : CreateResourceFamilyName(familyName!.Trim(), descriptor, normalizedRanges);
        return TryAddCore(
            familyName,
            data,
            style,
            descriptor,
            normalizedRanges,
            resourceFamilyName,
            maximumDecodedBytes: null,
            out _,
            out _);
    }

    internal bool TryAddBounded(
        string? familyName,
        byte[]? data,
        OfficeFontStyle style,
        OfficeFontUnicodeRangeSet? unicodeRanges,
        int maximumDecodedBytes,
        out int decodedBytes,
        out string? error) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumDecodedBytes);
        OfficeFontUnicodeRangeSet normalizedRanges = unicodeRanges ?? OfficeFontUnicodeRangeSet.All;
        string? resourceFamilyName = normalizedRanges.IsAll || string.IsNullOrWhiteSpace(familyName)
            ? familyName
            : CreateResourceFamilyName(familyName!.Trim(), style, normalizedRanges);
        return TryAddCore(
            familyName,
            data,
            style,
            OfficeFontFaceDescriptor.FromStyle(style),
            normalizedRanges,
            resourceFamilyName,
            maximumDecodedBytes,
            out decodedBytes,
            out error);
    }

    internal bool TryAddBounded(
        string? familyName,
        byte[]? data,
        OfficeFontFaceDescriptor descriptor,
        OfficeFontUnicodeRangeSet? unicodeRanges,
        int maximumDecodedBytes,
        out int decodedBytes,
        out string? error,
        bool applyDescriptorAxes = false) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumDecodedBytes);
        OfficeFontUnicodeRangeSet normalizedRanges = unicodeRanges ?? OfficeFontUnicodeRangeSet.All;
        string? resourceFamilyName = string.IsNullOrWhiteSpace(familyName)
            ? familyName
            : descriptor == OfficeFontFaceDescriptor.Regular && normalizedRanges.IsAll
                ? familyName!.Trim()
                : CreateResourceFamilyName(familyName!.Trim(), descriptor, normalizedRanges);
        return TryAddCore(
            familyName,
            data,
            descriptor.ToStyle(),
            descriptor,
            normalizedRanges,
            resourceFamilyName,
            maximumDecodedBytes,
            out decodedBytes,
            out error,
            applyDescriptorAxes);
    }

    /// <summary>Adds independent copies of all faces and fallback families from another collection.</summary>
    /// <param name="fonts">Faces to add; null adds nothing.</param>
    /// <param name="collisions">
    /// What happens to a registered face with the same family, resource family, and style. <see cref="OfficeFontCollisionPolicy.Replace"/>
    /// (the default) replaces it in place. <see cref="OfficeFontCollisionPolicy.Keep"/> keeps it, and the added faces are considered
    /// before existing fallback families while existing faces retain precedence.
    /// </param>
    /// <returns>This collection for fluent configuration.</returns>
    public OfficeFontFaceCollection AddRange(OfficeFontFaceCollection? fonts, OfficeFontCollisionPolicy collisions = OfficeFontCollisionPolicy.Replace) {
        if (fonts == null || ReferenceEquals(fonts, this)) {
            return this;
        }
        if (collisions == OfficeFontCollisionPolicy.Keep) return AddRangeKeepingExisting(fonts);
        if (collisions != OfficeFontCollisionPolicy.Replace) throw new ArgumentOutOfRangeException(nameof(collisions));
        AddFaces(fonts.Faces);
        foreach (string fallbackFamily in fonts.FallbackFamilies) {
            bool exists = false;
            foreach (string existing in _fallbackFamilies) {
                if (!string.Equals(existing, fallbackFamily, StringComparison.OrdinalIgnoreCase)) continue;
                exists = true;
                break;
            }
            if (!exists) FallbackFamiliesToChange.Add(fallbackFamily);
        }
        return this;
    }

    internal void AddFaces(IEnumerable<OfficeFontFace> faces) {
        foreach (OfficeFontFace face in faces) {
            OfficeFontFace copy = face.Clone();
            bool replaced = false;
            for (int index = _faces.Count - 1; index >= 0; index--) {
                OfficeFontFace existing = _faces[index];
                if (existing.Style == copy.Style
                    && string.Equals(existing.FamilyName, copy.FamilyName, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(existing.ResourceFamilyName, copy.ResourceFamilyName, StringComparison.OrdinalIgnoreCase)) {
                    FacesToChange[index] = copy;
                    replaced = true;
                    break;
                }
            }
            if (!replaced) {
                FacesToChange.Add(copy);
            }
        }
    }

    /// <summary>Registers a face at a position; faces at later positions win when two match equally well.</summary>
    internal OfficeFontFace InsertFace(int index, OfficeFontFace face, bool replace) {
        OfficeFontFace registered = face.Clone();
        if (replace) FacesToChange[index] = registered;
        else FacesToChange.Insert(index, registered);
        return registered;
    }

    private OfficeFontFaceCollection AddRangeKeepingExisting(OfficeFontFaceCollection fonts) {
        var additions = new List<OfficeFontFace>();
        foreach (OfficeFontFace face in fonts.Faces) {
            bool exists = _faces.Exists(existing =>
                existing.Style == face.Style
                && string.Equals(existing.FamilyName, face.FamilyName, StringComparison.OrdinalIgnoreCase)
                && string.Equals(existing.ResourceFamilyName, face.ResourceFamilyName, StringComparison.OrdinalIgnoreCase));
            if (!exists) {
                additions.Add(face.Clone());
            }
        }
        FacesToChange.InsertRange(0, additions);

        foreach (string fallbackFamily in fonts.FallbackFamilies) {
            if (!_fallbackFamilies.Exists(existing =>
                    string.Equals(existing, fallbackFamily, StringComparison.OrdinalIgnoreCase))) {
                FallbackFamiliesToChange.Add(fallbackFamily);
            }
        }

        return this;
    }

    /// <summary>
    /// This collection without the faces whose licence forbids embedding their outlines, sharing the remaining faces;
    /// the collection itself when nothing is left out.
    /// </summary>
    internal OfficeFontFaceCollection WithOutlineEmbeddingAllowed() {
        if (_faces.TrueForAll(static face => face.AllowsOutlineEmbedding)) return this;
        var embeddable = new OfficeFontFaceCollection {
            FontProgramProvider = FontProgramProvider,
            FontVariationResolver = FontVariationResolver
        };
        embeddable._faces.AddRange(_faces.FindAll(static face => face.AllowsOutlineEmbedding));
        embeddable._fallbackFamilies.AddRange(_fallbackFamilies);
        return embeddable;
    }

    /// <summary>Creates an independent collection snapshot.</summary>
    public OfficeFontFaceCollection Clone() {
        var clone = new OfficeFontFaceCollection {
            FontProgramProvider = FontProgramProvider,
            FontVariationResolver = FontVariationResolver
        };
        foreach (OfficeFontFace face in _faces) {
            clone._faces.Add(face.Clone());
        }
        clone._fallbackFamilies.AddRange(_fallbackFamilies);

        return clone;
    }

    /// <summary>Attempts to measure text with a matching scoped face.</summary>
    public bool TryMeasureText(string? text, double fontSize, string? familyNames, OfficeFontStyle style, out double width) =>
        TryMeasureText(text, fontSize, familyNames, OfficeFontFaceDescriptor.FromStyle(style), out width);

    /// <summary>Measures with the face that the numeric weight, stretch and slant select, which is the face text is drawn with.</summary>
    internal bool TryMeasureText(string? text, double fontSize, string? familyNames, OfficeFontFaceDescriptor descriptor, out double width) {
        width = 0D;
        if (string.IsNullOrEmpty(text) || fontSize <= 0D || double.IsNaN(fontSize) || double.IsInfinity(fontSize)) {
            return false;
        }
        if (_faces.Count == 0) return false;

        IReadOnlyList<OfficeFontFallbackRun> runs = PlanFallbackRuns(text, familyNames, descriptor);
        // Indexed: every measured word passes here, and foreach over the interface boxes an enumerator.
        for (int index = 0; index < runs.Count; index++) {
            OfficeFontFallbackRun run = runs[index];
            IOfficeFontProgram? font = ResolveForText(run.Text, run.FamilyRequest, descriptor, fontSize, out OfficeFontStyle _);
            if (font == null) return false;
            width += font.Measure(run.Text, fontSize);
        }
        return runs.Count > 0;
    }

    internal bool TryMeasureTextElements(
        string text,
        IReadOnlyList<string> elements,
        double fontSize,
        string? familyNames,
        OfficeFontStyle style,
        out IReadOnlyList<double> widths) {
        widths = Array.Empty<double>();
        if (string.IsNullOrEmpty(text) || elements.Count == 0 || fontSize <= 0D || double.IsNaN(fontSize) || double.IsInfinity(fontSize)) {
            return false;
        }
        if (_faces.Count == 0) return false;

        IReadOnlyList<OfficeFontFallbackRun> runs = PlanFallbackRuns(text, familyNames, style);
        var resolvedWidths = new List<double>(elements.Count);
        foreach (OfficeFontFallbackRun run in runs) {
            IOfficeFontProgram? font = ResolveForText(run.Text, run.FamilyRequest, style, fontSize, out OfficeFontStyle _);
            if (font == null) return false;
            var runElements = new List<string>();
            foreach (string element in OfficeTextElements.Enumerate(run.Text)) runElements.Add(element);
            resolvedWidths.AddRange(font.MeasureTextElements(runElements, fontSize));
        }
        if (resolvedWidths.Count != elements.Count) return false;
        widths = resolvedWidths.AsReadOnly();
        return true;
    }

    /// <summary>
    /// Splits text into grapheme-safe runs using the first scoped family whose selected face covers each text element.
    /// Unresolved elements retain the original family list for platform or adapter fallback.
    /// </summary>
    public IReadOnlyList<OfficeFontFallbackRun> PlanFallbackRuns(string? text, string? familyNames, OfficeFontStyle style = OfficeFontStyle.Regular) =>
        PlanFallbackRuns(text, familyNames, OfficeFontFaceDescriptor.FromStyle(style));

    /// <summary>
    /// Splits text into grapheme-safe runs after matching numeric weight, stretch, and slant for each family.
    /// </summary>
    public IReadOnlyList<OfficeFontFallbackRun> PlanFallbackRuns(
        string? text,
        string? familyNames,
        OfficeFontFaceDescriptor descriptor) {
        if (string.IsNullOrEmpty(text)) return Array.Empty<OfficeFontFallbackRun>();

        string requestedFamilies = familyNames?.Trim() ?? string.Empty;
        if (_faces.Count == 0) return Array.AsReadOnly(new[] { new OfficeFontFallbackRun(text!, requestedFamilies) });
        FallbackSelection selection = GetFallbackSelection(requestedFamilies, descriptor);
        bool cacheable = text!.Length <= MaximumCachedPlanLength;
        if (cacheable && selection.Plans.TryGetValue(text, out IReadOnlyList<OfficeFontFallbackRun>? planned)) return planned;
        IReadOnlyList<OfficeFontFace> candidates = selection.Candidates;
        if (candidates.Count == 0) {
            planned = Array.AsReadOnly(new[] { new OfficeFontFallbackRun(text, requestedFamilies) });
            if (cacheable) selection.Plans.TryAdd(text, planned);
            return planned;
        }

        HashSet<string> explicitlySelectedFaces = selection.ExplicitlySelectedFaces;
        List<OfficeFontFallbackRun>? runs = null;
        int runStart = 0;
        int position = 0;
        string? currentFamily = null;
        OfficeFontFace? currentFace = null;
        foreach (string element in OfficeTextElements.Enumerate(text)) {
            string family;
            OfficeFontFace? selectedFace;
            if (CanInheritWhitespace(element, currentFace, explicitlySelectedFaces)) {
                family = currentFamily!;
                selectedFace = currentFace;
            } else {
                if (!selection.Elements.TryGetValue(element, out var resolved)) {
                    OfficeFontFace? face = FindCoveringFace(element, selection);
                    if (face == null && OfficeTextElements.RemoveVariationSelectors(element) is { Length: > 0 } character
                        && character.Length != element.Length) face = FindCoveringFace(character, selection);
                    bool mappedFace = face != null;
                    if (face == null && OfficeMissingSpaceMetrics.ContainsEmSpace(element))
                        face = ResolveSynthesizedSpaceFace(element, currentFace, candidates, explicitlySelectedFaces);
                    resolved = (face?.ResourceFamilyName ?? requestedFamilies, face);
                    // Synthesis follows every mapped-glyph candidate and requires
                    // an eligible face for the complete element. Its preference
                    // for the preceding face depends on position, so do not cache it.
                    if ((mappedFace || !OfficeMissingSpaceMetrics.ContainsEmSpace(element))
                        && !selection.Elements.IsFull)
                        selection.Elements.TryAdd(element, resolved);
                }
                family = resolved.Family;
                selectedFace = resolved.Face;
            }
            // A family can supply different styled faces for adjacent glyphs.
            // Keep those runs separate so measuring or painting cannot resolve
            // the merged text to one less-preferred face covering the whole run.
            if (currentFamily != null && (!string.Equals(currentFamily, family, StringComparison.OrdinalIgnoreCase)
                || !ReferenceEquals(currentFace, selectedFace))) {
                (runs ??= new List<OfficeFontFallbackRun>()).Add(new OfficeFontFallbackRun(text.Substring(runStart, position - runStart), currentFamily, selection.ResolvedFamilyNames.Contains(currentFamily)));
                runStart = position;
            }

            currentFamily = family;
            currentFace = selectedFace;
            position += element.Length;
        }

        // The text is not empty, so its last element always leaves one run to finish.
        var last = new OfficeFontFallbackRun(runStart == 0 ? text : text.Substring(runStart), currentFamily ?? requestedFamilies,
            currentFamily != null && selection.ResolvedFamilyNames.Contains(currentFamily));
        IReadOnlyList<OfficeFontFallbackRun> plan;
        if (runs == null) {
            plan = Array.AsReadOnly(new[] { last });
        } else {
            runs.Add(last);
            plan = runs.AsReadOnly();
        }
        if (cacheable) selection.Plans.TryAdd(text, plan);
        return plan;
    }

    // Style lookups stay local to the supplied families: substitution diagnostics attribute the result to the family being probed.
    internal bool TryResolveFaceForText(
        string? text,
        string? familyNames,
        OfficeFontStyle style,
        out OfficeFontFace? face) {
        face = string.IsNullOrEmpty(text) ? null : ResolveStyledFaceForText(text!, familyNames, style);
        return face != null;
    }

    internal bool TryResolveFaceForText(string? text, string? familyNames, OfficeFontStyle style,
        double fontSize, out OfficeFontFace? face) {
        ValidateOpticalFontSize(fontSize);
        if (!TryResolveFaceForText(text, familyNames, style, out face)) return false;
        face = face!.ForOpticalSize(fontSize);
        return true;
    }

    /// <summary>
    /// Resolves the scoped face that covers the supplied text for a CSS/Office family list, matching numeric weight, stretch, and slant.
    /// This uses the same unicode-range and fallback rules as measurement and rendering.
    /// </summary>
    /// <param name="text">Text the face must cover.</param>
    /// <param name="familyNames">CSS/Office-style family list.</param>
    /// <param name="face">The resolved face, or null.</param>
    /// <param name="descriptor">Requested weight, stretch, and slant; the default is the regular upright face.</param>
    /// <param name="fontSize">
    /// Authored text size. When set, a built-in TrueType optical axis is selected automatically unless the variation resolver
    /// explicitly supplied opsz; provider-owned programs retain their provider-selected axes.
    /// </param>
    /// <returns><see langword="true"/> when a registered face covers the text.</returns>
    public bool TryResolveFaceForText(string? text, string? familyNames, out OfficeFontFace? face,
        OfficeFontFaceDescriptor descriptor = default, double? fontSize = null) {
        if (fontSize.HasValue) ValidateOpticalFontSize(fontSize.Value);
        if (!TryResolveFaceForTextCore(text, familyNames, descriptor, out face)) return false;
        if (fontSize.HasValue) face = face!.ForOpticalSize(fontSize.Value);
        return true;
    }

    private static void ValidateOpticalFontSize(double size) {
        if (size <= 0D || double.IsNaN(size) || double.IsInfinity(size))
            throw new ArgumentOutOfRangeException(nameof(size));
    }

    private bool TryResolveFaceForTextCore(
        string? text,
        string? familyNames,
        OfficeFontFaceDescriptor descriptor,
        out OfficeFontFace? face) {
        face = null;
        if (string.IsNullOrEmpty(text) || string.IsNullOrWhiteSpace(familyNames)) return false;
        FallbackSelection selection = GetFallbackSelection(familyNames!.Trim(), descriptor);
        // Without candidates no text resolves, so there is nothing to look up or remember.
        if (selection.Candidates.Count == 0) return false;
        bool cacheable = text!.Length <= MaximumCachedPlanLength;
        if (cacheable && selection.FacesForText.TryGetValue(text, out face)) return face != null;
        face = SelectFaceForText(text, selection);
        if (cacheable) selection.FacesForText.TryAdd(text, face);
        return face != null;
    }

    private static OfficeFontFace? FindCoveringFace(string element, FallbackSelection selection) {
        foreach (OfficeFontFace candidate in selection.Candidates) {
            bool explicitlySelected = selection.ExplicitlySelectedFaces.Contains(candidate.ResourceFamilyName);
            if (explicitlySelected ? candidate.HasGlyphs(element) : candidate.Covers(element)) return candidate;
        }
        return null;
    }

    private static OfficeFontFace? SelectFaceForText(string text, FallbackSelection selection) {
        IReadOnlyList<OfficeFontFace> candidates = selection.Candidates;
        HashSet<string> explicitlySelectedFaces = selection.ExplicitlySelectedFaces;
        foreach (OfficeFontFace candidate in candidates) {
            bool explicitlySelected = explicitlySelectedFaces.Contains(candidate.ResourceFamilyName);
            if (CoversPlannedText(candidate, text, requireUnicodeRange: !explicitlySelected)) return candidate;
        }
        if (OfficeMissingSpaceMetrics.ContainsEmSpace(text)) {
            foreach (OfficeFontFace candidate in candidates) {
                bool explicitlySelected = explicitlySelectedFaces.Contains(candidate.ResourceFamilyName);
                if (CoversPlannedText(candidate, text, requireUnicodeRange: !explicitlySelected, allowSpaceSynthesis: true)) return candidate;
            }
        }
        string characters = OfficeTextElements.RemoveVariationSelectors(text);
        return characters.Length != 0 && characters.Length != text.Length ? SelectFaceForText(characters, selection) : null;
    }

    internal IOfficeFontProgram? ResolveForText(string text, string? familyNames, OfficeFontStyle style, out OfficeFontStyle resolvedStyle) {
        OfficeFontFace? face = ResolveStyledFaceForText(text, familyNames, style);
        resolvedStyle = face?.Style ?? OfficeFontStyle.Regular;
        return face?.Program;
    }

    internal IOfficeFontProgram? ResolveForText(string text, string? familyNames, OfficeFontStyle style,
        double fontSize, out OfficeFontStyle resolvedStyle) {
        OfficeFontFace? face = ResolveStyledFaceForText(text, familyNames, style);
        resolvedStyle = face?.Style ?? OfficeFontStyle.Regular;
        return face?.ForOpticalSize(fontSize).Program;
    }

    internal IOfficeFontProgram? ResolveForText(string text, string? familyNames, OfficeFontFaceDescriptor descriptor, out OfficeFontStyle resolvedStyle) =>
        ResolveForText(text, familyNames, descriptor, fontSize: null, out resolvedStyle);

    internal IOfficeFontProgram? ResolveForText(string text, string? familyNames, OfficeFontFaceDescriptor descriptor,
        double fontSize, out OfficeFontStyle resolvedStyle) =>
        ResolveForText(text, familyNames, descriptor, (double?)fontSize, out resolvedStyle);

    private IOfficeFontProgram? ResolveForText(string text, string? familyNames, OfficeFontFaceDescriptor descriptor,
        double? fontSize, out OfficeFontStyle resolvedStyle) {
        resolvedStyle = OfficeFontStyle.Regular;
        OfficeFontFace? face = null;
        if (!TryResolveFaceForTextCore(text, familyNames, descriptor, out face)
            && string.IsNullOrEmpty(text) && !string.IsNullOrWhiteSpace(familyNames)) {
            // Every line asks for the face of its empty strut, so this shares the remembered candidates.
            IReadOnlyList<OfficeFontFace> candidates = GetFallbackSelection(familyNames!.Trim(), descriptor).Candidates;
            if (candidates.Count > 0) face = candidates[0];
        }
        if (face == null) return null;
        resolvedStyle = face.Descriptor.ToStyle();
        return fontSize.HasValue ? face.ForOpticalSize(fontSize.Value).Program : face.ParsedFont;
    }

    internal OfficeFontFace? ResolveStyledFaceForText(string text, string? familyNames, OfficeFontStyle style) {
        if (string.IsNullOrEmpty(familyNames) || _faces.Count == 0) return null;
        OfficeFontFaceDescriptor requested = OfficeFontFaceDescriptor.FromStyle(style);
        // A style lookup remains local to its supplied families. Callers such as
        // substitution diagnostics attribute the result to the family being probed.
        // Fallback-run planning supplies explicit resource families for rendering.
        foreach (string family in ParseFamilies(familyNames!)) {
            foreach ((OfficeFontFace face, _) in ResolveFamilyCandidates(family, requested)) {
                bool explicitResource = string.Equals(face.ResourceFamilyName, family, StringComparison.OrdinalIgnoreCase);
                if (CoversPlannedText(face, text, requireUnicodeRange: !explicitResource)) return face;
            }
        }
        if (OfficeMissingSpaceMetrics.ContainsEmSpace(text)) {
            foreach (string family in ParseFamilies(familyNames!)) {
                foreach ((OfficeFontFace face, _) in ResolveFamilyCandidates(family, requested)) {
                    bool explicitResource = string.Equals(face.ResourceFamilyName, family, StringComparison.OrdinalIgnoreCase);
                    if (CoversPlannedText(face, text, requireUnicodeRange: !explicitResource, allowSpaceSynthesis: true)) return face;
                }
            }
        }
        string characters = OfficeTextElements.RemoveVariationSelectors(text);
        return characters.Length != 0 && characters.Length != text.Length ? ResolveStyledFaceForText(characters, familyNames, style) : null;
    }

    /// <summary>Matches an authored family or resolved resource name, including the shared mathematical generic.</summary>
    internal static bool MatchesFamily(OfficeFontFace face, string family) =>
        string.Equals(face.FamilyName, family, StringComparison.OrdinalIgnoreCase)
        || string.Equals(face.ResourceFamilyName, family, StringComparison.OrdinalIgnoreCase)
        || OfficeSystemFontFamilyAliases.IsMath(family) && OfficeSystemFontFamilyAliases.MathFamilyRank(face.FamilyName) != int.MaxValue;

    private static bool HasTrueTypeCollectionSignature(byte[]? data) =>
        data != null
        && data.Length >= 4
        && data[0] == (byte)'t'
        && data[1] == (byte)'t'
        && data[2] == (byte)'c'
        && data[3] == (byte)'f';


    private static string CreateResourceFamilyName(
        string familyName,
        OfficeFontStyle style,
        OfficeFontUnicodeRangeSet ranges) {
        string value = ((int)OfficeFontFace.NormalizeStyle(style)).ToString(System.Globalization.CultureInfo.InvariantCulture)
            + "|"
            + ranges.ToStableKey();
        uint hash = 2166136261;
        for (int index = 0; index < value.Length; index++) {
            hash ^= value[index];
            hash *= 16777619;
        }
        return familyName + "__officeimo_" + hash.ToString("x8", System.Globalization.CultureInfo.InvariantCulture);
    }

    private static string CreateResourceFamilyName(
        string familyName,
        OfficeFontFaceDescriptor descriptor,
        OfficeFontUnicodeRangeSet ranges) {
        string value = descriptor.Weight.ToString(System.Globalization.CultureInfo.InvariantCulture)
            + "|"
            + OfficeIMO.Core.Internal.OfficeRoundTripText.Format(descriptor.StretchPercent, System.Globalization.CultureInfo.InvariantCulture)
            + "|"
            + ((int)descriptor.Slant).ToString(System.Globalization.CultureInfo.InvariantCulture)
            + "|"
            + OfficeIMO.Core.Internal.OfficeRoundTripText.Format(descriptor.ObliqueAngleDegrees, System.Globalization.CultureInfo.InvariantCulture)
            + "|"
            + ranges.ToStableKey();
        uint hash = 2166136261;
        for (int index = 0; index < value.Length; index++) {
            hash ^= value[index];
            hash *= 16777619;
        }
        return familyName + "__officeimo_" + hash.ToString("x8", System.Globalization.CultureInfo.InvariantCulture);
    }
}
