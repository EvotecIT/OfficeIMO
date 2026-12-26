namespace OfficeIMO.Html;

/// <summary>
/// Computed-style snapshot for one HTML element.
/// </summary>
public sealed class HtmlComputedStyle {
    private static readonly IReadOnlyDictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace> EmptyCascadeTraces =
        new System.Collections.ObjectModel.ReadOnlyDictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace>(
            new Dictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace>(HtmlCssPropertyNameComparer.Instance));
    private readonly Dictionary<string, string> _properties;
    private readonly IReadOnlyDictionary<string, string> _readOnlyProperties;
    private readonly HashSet<string> _inheritedProperties;
    private readonly HashSet<string> _resetProperties;
    private readonly HashSet<string> _originRevertedProperties;
    private readonly HashSet<string> _specifiedProperties;
    // The bolder or lighter keyword behind an absolute font-weight, which depends on the parent.
    /// <summary>Authored declarations the style engine dropped, for the conversion report.</summary>
    internal IReadOnlyList<KeyValuePair<string, string>>? IgnoredDeclarations { get; set; }
    private HtmlRelativeFontKeywords _relativeFont;
    private readonly Dictionary<string, HtmlCssCascadePriority> _cascadePriorities;
    private readonly IReadOnlyDictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace> _cascadeTraces;
    // Layout asks every element for well over a hundred properties, and most elements declare a few of them.
    // These filters answer most absent names before the name is hashed.
    private readonly ulong _propertyNames;
    private readonly ulong _inheritedNames;
    private readonly ulong _resetNames;
    private readonly ulong _cascadeStateNames;

    internal HtmlComputedStyle(
        IDictionary<string, string> properties,
        IEnumerable<string>? inheritedProperties = null,
        IEnumerable<string>? resetProperties = null,
        IEnumerable<string>? originRevertedProperties = null,
        IEnumerable<string>? specifiedProperties = null,
        IDictionary<string, HtmlCssCascadePriority>? cascadePriorities = null,
        IDictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace>? cascadeTraces = null) {
        _properties = new Dictionary<string, string>(properties ?? throw new ArgumentNullException(nameof(properties)), HtmlCssPropertyNameComparer.Instance);
        _readOnlyProperties = new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(_properties);
        _inheritedProperties = new HashSet<string>(inheritedProperties ?? Array.Empty<string>(), HtmlCssPropertyNameComparer.Instance);
        _resetProperties = new HashSet<string>(resetProperties ?? Array.Empty<string>(), HtmlCssPropertyNameComparer.Instance);
        _originRevertedProperties = new HashSet<string>(originRevertedProperties ?? Array.Empty<string>(), HtmlCssPropertyNameComparer.Instance);
        _specifiedProperties = new HashSet<string>(specifiedProperties ?? Array.Empty<string>(), HtmlCssPropertyNameComparer.Instance);
        _cascadePriorities = new Dictionary<string, HtmlCssCascadePriority>(cascadePriorities ?? new Dictionary<string, HtmlCssCascadePriority>(), HtmlCssPropertyNameComparer.Instance);
        _cascadeTraces = cascadeTraces == null || cascadeTraces.Count == 0
            ? EmptyCascadeTraces
            : new System.Collections.ObjectModel.ReadOnlyDictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace>(
                new Dictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace>(cascadeTraces, HtmlCssPropertyNameComparer.Instance));
        InitializeNameFilters(out _propertyNames, out _inheritedNames, out _resetNames, out _cascadeStateNames);
    }

    private HtmlComputedStyle(
        Dictionary<string, string> properties,
        HashSet<string> inheritedProperties,
        HashSet<string> resetProperties,
        HashSet<string> originRevertedProperties,
        HashSet<string> specifiedProperties,
        Dictionary<string, HtmlCssCascadePriority> cascadePriorities,
        Dictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace>? cascadeTraces) {
        _properties = properties;
        _readOnlyProperties = new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(_properties);
        _inheritedProperties = inheritedProperties;
        _resetProperties = resetProperties;
        _originRevertedProperties = originRevertedProperties;
        _specifiedProperties = specifiedProperties;
        _cascadePriorities = cascadePriorities;
        _cascadeTraces = cascadeTraces == null || cascadeTraces.Count == 0 ? EmptyCascadeTraces : cascadeTraces;
        InitializeNameFilters(out _propertyNames, out _inheritedNames, out _resetNames, out _cascadeStateNames);
    }

    private void InitializeNameFilters(out ulong properties, out ulong inherited, out ulong reset, out ulong cascadeState) {
        properties = 0UL;
        foreach (string name in _properties.Keys) properties |= NameFilter(name);
        inherited = NameFilter(_inheritedProperties);
        reset = NameFilter(_resetProperties);
        cascadeState = properties | inherited | reset | NameFilter(_originRevertedProperties) | NameFilter(_specifiedProperties);
        foreach (string name in _cascadePriorities.Keys) cascadeState |= NameFilter(name);
    }

    private static ulong NameFilter(HashSet<string> names) {
        ulong filter = 0UL;
        foreach (string name in names) filter |= NameFilter(name);
        return filter;
    }

    /// <summary>
    /// Selects one filter bit from the length and two characters of a name. Names equal under
    /// <see cref="HtmlCssPropertyNameComparer"/> select the same bit; a name with a non-ASCII character
    /// among those two selects every bit, so its lookup is never skipped.
    /// </summary>
    private static ulong NameFilter(string name) {
        if (name.Length == 0) return ulong.MaxValue;
        char first = name[0];
        char middle = name[name.Length / 2];
        if ((first | middle) > '\u007F') return ulong.MaxValue;
        // ASCII letters differ from their other case only in bit 5.
        int hash = (first | 0x20) * 31 + (middle | 0x20) * 7 + name.Length;
        return 1UL << (hash & 63);
    }

    private static bool MayContain(ulong filter, string name) => (filter & NameFilter(name)) != 0UL;

    internal static HtmlComputedStyle FromOwnedCollections(
        Dictionary<string, string> properties,
        HashSet<string> inheritedProperties,
        HashSet<string> resetProperties,
        HashSet<string> originRevertedProperties,
        HashSet<string> specifiedProperties,
        Dictionary<string, HtmlCssCascadePriority> cascadePriorities,
        Dictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace>? cascadeTraces,
        HtmlRelativeFontKeywords relativeFont = default) =>
        new HtmlComputedStyle(properties, inheritedProperties, resetProperties, originRevertedProperties,
            specifiedProperties, cascadePriorities, cascadeTraces) { _relativeFont = relativeFont };

    /// <summary>Shares immutable declarations while keeping each element's resolved font context independent.</summary>
    internal HtmlComputedStyle CreateElementSnapshot() {
        var snapshot = (HtmlComputedStyle)MemberwiseClone();
        snapshot.ResolvedFontSizePoints = null;
        snapshot.FontSizeContext = null;
        return snapshot;
    }

    /// <summary>Identifies the complete immutable declaration payload shared by per-element snapshots.</summary>
    /// <remarks>Every owned construction creates a new property map; only element snapshots share it and the accompanying cascade metadata.</remarks>
    internal object DeclarationIdentity => _readOnlyProperties;

    /// <summary>All computed properties known to the lightweight style engine.</summary>
    public IReadOnlyDictionary<string, string> Properties => _readOnlyProperties;

    /// <summary>
    /// Gets the resolved effective font size in points after relative units, percentages,
    /// and CSS font-size keywords have been evaluated against their inherited context.
    /// </summary>
    public double? ResolvedFontSizePoints { get; internal set; }

    // Retain CSS size provenance independently of the selected physical face.
    internal HtmlFontSizeContext? FontSizeContext { get; set; }

    /// <summary>Gets a computed property value or an empty string when no value is known.</summary>
    public string GetValue(string propertyName) {
        if (string.IsNullOrWhiteSpace(propertyName)) {
            return string.Empty;
        }

        string name = propertyName.Trim();
        return MayContain(_propertyNames, name) && _properties.TryGetValue(name, out string? value) ? value : string.Empty;
    }

    /// <summary>
    /// Returns the provider-independent typed value for a computed property when its current
    /// OfficeIMO grammar slice accepts the value. Layout-dependent percentages remain in the
    /// returned expression until a caller supplies a used-value resolution context.
    /// </summary>
    public bool TryGetTypedValue(string propertyName, out OfficeIMO.Html.Css.HtmlCssPropertyValue? value) {
        value = null;
        string computed = GetValue(propertyName);
        if (computed.Length == 0) return false;
        OfficeIMO.Html.Css.HtmlCssPropertyParseResult parsed;
        try {
            parsed = OfficeIMO.Html.Css.HtmlCssPropertyParser.Parse(propertyName, computed);
        } catch (HtmlLimitExceededException exception) {
            throw HtmlLimitConversion.ToShared(exception);
        }
        if (parsed.Status != OfficeIMO.Html.Css.HtmlCssPropertyParseStatus.Parsed) return false;
        value = parsed.Value;
        return value != null;
    }

    internal bool IsInheritedValue(string propertyName) =>
        !string.IsNullOrWhiteSpace(propertyName) && Contains(_inheritedNames, _inheritedProperties, propertyName.Trim());

    private static bool Contains(ulong filter, HashSet<string> names, string name) =>
        MayContain(filter, name) && names.Contains(name);

    /// <summary>Content width this query container was resolved against; null when it isn't one.</summary>
    internal double? ContainerInlineSize { get; set; }

    internal bool IsImplicitlyInheritedValue(string propertyName) {
        if (string.IsNullOrWhiteSpace(propertyName)) return false;
        string name = propertyName.Trim();
        return Contains(_inheritedNames, _inheritedProperties, name)
            && _cascadePriorities.TryGetValue(name, out HtmlCssCascadePriority priority)
            && priority.IsImplicitInheritance;
    }

    /// <summary>Returns an owned cascade explanation for a property in the implemented grammar slice.</summary>
    public bool TryGetCascadeTrace(string propertyName, out OfficeIMO.Html.Css.HtmlCssCascadeTrace? trace) {
        if (string.IsNullOrWhiteSpace(propertyName)) {
            trace = null;
            return false;
        }
        return _cascadeTraces.TryGetValue(propertyName.Trim(), out trace);
    }

    /// <summary>Gets an owned cascade explanation, or null when the property's trace slice is not implemented.</summary>
    public OfficeIMO.Html.Css.HtmlCssCascadeTrace? GetCascadeTrace(string propertyName) =>
        TryGetCascadeTrace(propertyName, out OfficeIMO.Html.Css.HtmlCssCascadeTrace? trace) ? trace : null;

    internal bool IsResetValue(string propertyName) =>
        !string.IsNullOrWhiteSpace(propertyName) && Contains(_resetNames, _resetProperties, propertyName.Trim());

    internal bool IsOriginRevertedValue(string propertyName) =>
        !string.IsNullOrWhiteSpace(propertyName) && _originRevertedProperties.Contains(propertyName.Trim());

    internal bool IsSpecifiedValue(string propertyName) =>
        !string.IsNullOrWhiteSpace(propertyName) && _specifiedProperties.Contains(propertyName.Trim());

    internal bool HasCascadeState(string propertyName) {
        if (string.IsNullOrWhiteSpace(propertyName)) return false;
        string name = propertyName.Trim();
        if (!MayContain(_cascadeStateNames, name)) return false;
        return _properties.ContainsKey(name)
            || _inheritedProperties.Contains(name)
            || _resetProperties.Contains(name)
            || _originRevertedProperties.Contains(name)
            || _specifiedProperties.Contains(name)
            || _cascadePriorities.ContainsKey(name);
    }

    internal bool HasCascadeStateMatching(Func<string, bool> predicate) {
        ArgumentNullException.ThrowIfNull(predicate);
        return _properties.Keys.Any(predicate)
            || _inheritedProperties.Any(predicate)
            || _resetProperties.Any(predicate)
            || _originRevertedProperties.Any(predicate)
            || _specifiedProperties.Any(predicate)
            || _cascadePriorities.Keys.Any(predicate);
    }

    /// <summary>What <paramref name="classify"/> says about the names <see cref="HasCascadeStateMatching"/> looks at, combined.</summary>
    internal PropertyNameFacts CombineCascadeNameFacts(Func<string, PropertyNameFacts> classify) {
        PropertyNameFacts facts = 0;
        foreach (KeyValuePair<string, string> property in _properties) facts |= classify(property.Key);
        foreach (KeyValuePair<string, HtmlCssCascadePriority> priority in _cascadePriorities) facts |= classify(priority.Key);
        if (facts == PropertyNameFacts.All) return facts;
        foreach (string name in _inheritedProperties) facts |= classify(name);
        foreach (string name in _resetProperties) facts |= classify(name);
        foreach (string name in _originRevertedProperties) facts |= classify(name);
        foreach (string name in _specifiedProperties) facts |= classify(name);
        return facts;
    }

    internal bool ShouldOverride(string candidateProperty, string existingProperty) {
        if (!_cascadePriorities.TryGetValue(candidateProperty, out HtmlCssCascadePriority candidate)) return true;
        return !_cascadePriorities.TryGetValue(existingProperty, out HtmlCssCascadePriority existing)
            || candidate.OutranksOrEquals(existing);
    }

    /// <summary>
    /// Returns this style as it computes under another parent: its own declarations stay, and every inherited
    /// value comes from <paramref name="parent"/>. Custom properties are already substituted and don't change.
    /// </summary>
    internal HtmlComputedStyle InheritFrom(HtmlComputedStyle parent) {
        var properties = new Dictionary<string, string>(_properties, HtmlCssPropertyNameComparer.Instance);
        var inherited = new HashSet<string>(_inheritedProperties, HtmlCssPropertyNameComparer.Instance);
        Dictionary<string, HtmlCssCascadePriority> priorities = CopyCascadePriorities();
        foreach (string name in _inheritedProperties) {
            if (name.StartsWith("--", StringComparison.Ordinal) || parent._properties.ContainsKey(name)) continue;
            properties.Remove(name);
            // An explicit inherit still takes the parent's initial value rather than the element's default.
            if (!IsImplicitlyInheritedValue(name)) continue;
            inherited.Remove(name);
            priorities.Remove(name);
        }
        foreach (KeyValuePair<string, string> pair in parent._properties) {
            if (pair.Key.StartsWith("--", StringComparison.Ordinal)) continue;
            if (inherited.Contains(pair.Key)) {
                properties[pair.Key] = pair.Value;
            } else if (HtmlComputedStyleEngine.IsInheritedProperty(pair.Key) && !HasCascadeState(pair.Key)) {
                properties[pair.Key] = pair.Value;
                inherited.Add(pair.Key);
                priorities[pair.Key] = HtmlCssCascadePriority.ImplicitInheritance;
            }
        }
        if (_relativeFont.Weight != null) {
            properties["font-weight"] = HtmlComputedStyleEngine.ResolveRelativeFontWeight(_relativeFont.Weight, parent._properties);
        }
        if (_relativeFont.Stretch != null) {
            properties["font-stretch"] = HtmlComputedStyleEngine.ResolveRelativeFontStretch(_relativeFont.Stretch, parent._properties);
        }
        return new HtmlComputedStyle(properties, inherited, _resetProperties, _originRevertedProperties,
            _specifiedProperties, priorities, cascadeTraces: null) {
            _relativeFont = _relativeFont,
            IgnoredDeclarations = IgnoredDeclarations
        };
    }

    internal HtmlComputedStyle WithMappedProperties(
        Dictionary<string, string> properties,
        Dictionary<string, HtmlCssCascadePriority> cascadePriorities,
        IReadOnlyList<(string Source, string Target)> mappings) {
        var inheritedProperties = new HashSet<string>(_inheritedProperties, HtmlCssPropertyNameComparer.Instance);
        var resetProperties = new HashSet<string>(_resetProperties, HtmlCssPropertyNameComparer.Instance);
        var originRevertedProperties = new HashSet<string>(_originRevertedProperties, HtmlCssPropertyNameComparer.Instance);
        var specifiedProperties = new HashSet<string>(_specifiedProperties, HtmlCssPropertyNameComparer.Instance);
        foreach ((string source, string target) in mappings) {
            MirrorMembership(_inheritedProperties, inheritedProperties, source, target);
            MirrorMembership(_resetProperties, resetProperties, source, target);
            MirrorMembership(_originRevertedProperties, originRevertedProperties, source, target);
            MirrorMembership(_specifiedProperties, specifiedProperties, source, target);
        }
        var style = new HtmlComputedStyle(
            properties,
            inheritedProperties,
            resetProperties,
            originRevertedProperties,
            specifiedProperties,
            cascadePriorities,
            _cascadeTraces.Count == 0
                ? null
                : _cascadeTraces.ToDictionary(
                    pair => pair.Key,
                    pair => pair.Value,
                    HtmlCssPropertyNameComparer.Instance));
        style.ResolvedFontSizePoints = ResolvedFontSizePoints;
        style.FontSizeContext = FontSizeContext;
        style._relativeFont = _relativeFont;
        style.IgnoredDeclarations = IgnoredDeclarations;
        return style;
    }

    private static void MirrorMembership(
        HashSet<string> sourceSet,
        HashSet<string> targetSet,
        string source,
        string target) {
        if (sourceSet.Contains(source)) targetSet.Add(target);
        else targetSet.Remove(target);
    }

    internal Dictionary<string, HtmlCssCascadePriority> CopyCascadePriorities() =>
        new Dictionary<string, HtmlCssCascadePriority>(_cascadePriorities, HtmlCssPropertyNameComparer.Instance);

    internal bool TryGetCascadePriority(string propertyName, out HtmlCssCascadePriority priority) =>
        _cascadePriorities.TryGetValue(propertyName, out priority);
}

internal readonly struct HtmlCssCascadePriority : IEquatable<HtmlCssCascadePriority> {
    internal HtmlCssCascadePriority(
        bool inherited,
        bool important,
        bool inline,
        CascadeLayerOrder? layerOrder,
        int ids,
        int classes,
        int elements,
        int ruleOrder,
        int declarationOrder) {
        Inherited = inherited;
        Important = important;
        Inline = inline;
        LayerOrder = layerOrder;
        Ids = ids;
        Classes = classes;
        Elements = elements;
        RuleOrder = ruleOrder;
        DeclarationOrder = declarationOrder;
    }

    internal static HtmlCssCascadePriority ImplicitInheritance { get; } = new HtmlCssCascadePriority(
        inherited: true, important: false, inline: false, layerOrder: null,
        ids: -1, classes: -1, elements: -1, ruleOrder: -1, declarationOrder: -1);

    internal bool Inherited { get; }
    internal bool Important { get; }
    internal bool Inline { get; }
    internal CascadeLayerOrder? LayerOrder { get; }
    internal int Ids { get; }
    internal int Classes { get; }
    internal int Elements { get; }
    internal int RuleOrder { get; }
    internal int DeclarationOrder { get; }
    internal bool IsImplicitInheritance =>
        Inherited && !Important && !Inline && LayerOrder == null
        && Ids < 0 && Classes < 0 && Elements < 0 && RuleOrder < 0 && DeclarationOrder < 0;

    /// <summary>Compares the complete cascade provenance without reflective value-type equality.</summary>
    public bool Equals(HtmlCssCascadePriority other) =>
        Inherited == other.Inherited && Important == other.Important && Inline == other.Inline
        && Equals(LayerOrder, other.LayerOrder) && Ids == other.Ids && Classes == other.Classes
        && Elements == other.Elements && RuleOrder == other.RuleOrder
        && DeclarationOrder == other.DeclarationOrder;

    public override bool Equals(object? obj) => obj is HtmlCssCascadePriority other && Equals(other);

    public override int GetHashCode() {
        unchecked {
            int hash = 17;
            hash = hash * 31 + Inherited.GetHashCode();
            hash = hash * 31 + Important.GetHashCode();
            hash = hash * 31 + Inline.GetHashCode();
            hash = hash * 31 + (LayerOrder?.GetHashCode() ?? 0);
            hash = hash * 31 + Ids;
            hash = hash * 31 + Classes;
            hash = hash * 31 + Elements;
            hash = hash * 31 + RuleOrder;
            return hash * 31 + DeclarationOrder;
        }
    }

    internal bool OutranksOrEquals(HtmlCssCascadePriority existing) {
        if (existing.Inherited != Inherited) return !Inherited;
        return OutranksOrEqualsAsDeclaration(existing);
    }

    // Compares two of an element's own declarations, an explicit inherit among them, by cascade order.
    internal bool OutranksOrEqualsAsDeclaration(HtmlCssCascadePriority existing) {
        if (Important != existing.Important) return Important;
        if (Important && CascadeLayerOrder.IsShadowTree(LayerOrder) != CascadeLayerOrder.IsShadowTree(existing.LayerOrder)) return CascadeLayerOrder.IsShadowTree(LayerOrder);
        if (Important && Inline != existing.Inline) return Inline;
        if ((LayerOrder != null) != (existing.LayerOrder != null)) {
            return Important ? LayerOrder != null : LayerOrder == null;
        }
        if (LayerOrder != null && existing.LayerOrder != null) {
            int layerComparison = LayerOrder.CompareTo(existing.LayerOrder);
            if (layerComparison != 0) return Important ? layerComparison < 0 : layerComparison > 0;
        }
        if (Ids != existing.Ids) return Ids > existing.Ids;
        if (Classes != existing.Classes) return Classes > existing.Classes;
        if (Elements != existing.Elements) return Elements > existing.Elements;
        if (RuleOrder != existing.RuleOrder) return RuleOrder > existing.RuleOrder;
        return DeclarationOrder >= existing.DeclarationOrder;
    }
}

internal sealed class HtmlCssPropertyNameComparer : IEqualityComparer<string> {
    internal static HtmlCssPropertyNameComparer Instance { get; } = new HtmlCssPropertyNameComparer();

    private HtmlCssPropertyNameComparer() {
    }

    public bool Equals(string? x, string? y) {
        if (ReferenceEquals(x, y)) return true;
        return IsCustomProperty(x) || IsCustomProperty(y)
            ? StringComparer.Ordinal.Equals(x, y)
            : StringComparer.OrdinalIgnoreCase.Equals(x, y);
    }

    public int GetHashCode(string value) =>
        IsCustomProperty(value)
            ? StringComparer.Ordinal.GetHashCode(value)
            : StringComparer.OrdinalIgnoreCase.GetHashCode(value);

    // Every style lookup hashes its name; two character tests avoid a culture-free StartsWith call.
    private static bool IsCustomProperty(string? value) =>
        value != null && value.Length >= 2 && value[0] == '-' && value[1] == '-';
}

/// <summary>Groups of properties a style resolver can skip when no declaration of an element belongs to them.</summary>
[Flags]
internal enum PropertyNameFacts {
    Logical = 1,
    OptionalLayoutGroup = 2,
    Paint = 4,
    All = Logical | OptionalLayoutGroup | Paint
}
