namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private const int MaximumDeclarationFacts = 1024;
    private readonly Dictionary<object, DeclarationFacts> _declarationFacts = new();

    private readonly Dictionary<object, HtmlRenderBoxStyle> _declarationStyles = new();

    /// <summary>Boxes with the same declarations, such as repeated cards, mostly have the same values and keep them once.</summary>
    private void ShareValuesOfSameDeclarations(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        if (_declarationStyles.TryGetValue(computed.DeclarationIdentity, out HtmlRenderBoxStyle? earlier)) style.ShareEqualValues(earlier);
        else if (_declarationStyles.Count < MaximumDeclarationFacts) _declarationStyles.Add(computed.DeclarationIdentity, style);
    }

    /// <summary>Reuses only immutable declaration predicates; character metrics and used values still resolve in the current context.</summary>
    private DeclarationFacts GetDeclarationFacts(HtmlComputedStyle computed) {
        object identity = computed.DeclarationIdentity;
        if (_declarationFacts.TryGetValue(identity, out DeclarationFacts facts)) return facts;
        // Computed ordinary declarations already contain resolved var() values;
        // unused inherited custom payloads cannot affect character-unit sizing.
        PropertyNameFacts names = computed.CombineCascadeNameFacts(static name => ClassifyPropertyName(name));
        facts = new DeclarationFacts(computed.Properties.Any(pair =>
                !pair.Key.StartsWith("--", StringComparison.Ordinal) && ContainsCharacterUnit(pair.Value)),
            (names & PropertyNameFacts.Logical) != 0,
            (names & PropertyNameFacts.OptionalLayoutGroup) != 0,
            (names & PropertyNameFacts.Paint) != 0,
            // Background percentages resolve against the painted box. A background shorthand always carries some.
            computed.Properties.Any(pair => pair.Value.IndexOf('%') >= 0
                && !pair.Key.StartsWith("--", StringComparison.Ordinal)
                && !pair.Key.StartsWith("background", StringComparison.OrdinalIgnoreCase)));
        if (_declarationFacts.Count < MaximumDeclarationFacts) _declarationFacts.Add(identity, facts);
        return facts;
    }

    // What a property name says on its own, worked out once for each supported property. Any other name, such as a
    // custom property, comes from the document and is never kept. The table has its own class so that it is built
    // after the resolver's other static lists, which the checks read.
    private static class SupportedPropertyFacts {
        internal static readonly Dictionary<string, PropertyNameFacts> ByName =
            HtmlComputedStyleEngine.SupportedPropertyNames.ToDictionary(static name => name, ReadPropertyNameFacts, StringComparer.Ordinal);
    }

    private static PropertyNameFacts ClassifyPropertyName(string name) =>
        SupportedPropertyFacts.ByName.TryGetValue(name, out PropertyNameFacts facts) ? facts : ReadPropertyNameFacts(name);

    private static PropertyNameFacts ReadPropertyNameFacts(string name) =>
        (IsLogicalPropertyName(name) ? PropertyNameFacts.Logical : 0)
        | (IsOptionalLayoutGroupProperty(name) ? PropertyNameFacts.OptionalLayoutGroup : 0)
        | (IsPaintProperty(name) ? PropertyNameFacts.Paint : 0);

    private static bool IsOptionalLayoutGroupProperty(string name) =>
        string.Equals(name, "all", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "flex", StringComparison.OrdinalIgnoreCase)
        || name.StartsWith("flex-", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "columns", StringComparison.OrdinalIgnoreCase)
        || name.StartsWith("column-", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "grid", StringComparison.OrdinalIgnoreCase)
        || name.StartsWith("grid-", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "gap", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "row-gap", StringComparison.OrdinalIgnoreCase)
        || name.StartsWith("align-", StringComparison.OrdinalIgnoreCase)
        || name.StartsWith("justify-", StringComparison.OrdinalIgnoreCase)
        || name.StartsWith("place-", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "order", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "-webkit-box-orient", StringComparison.OrdinalIgnoreCase);

    private static bool IsPaintProperty(string name) =>
        string.Equals(name, "all", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "background", StringComparison.OrdinalIgnoreCase)
        || name.StartsWith("background-", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "border-image", StringComparison.OrdinalIgnoreCase)
        || name.StartsWith("border-image-", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "opacity", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "transform", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "scale", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "transform-origin", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "clip-path", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "box-decoration-break", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "box-shadow", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "text-shadow", StringComparison.OrdinalIgnoreCase)
        || HtmlComputedStyleEngine.IsPaintEffectProperty(name)
        || UnimplementedProperties.Contains(name, StringComparer.OrdinalIgnoreCase);

    private readonly record struct DeclarationFacts(
        bool HasCharacterUnits, bool HasLogicalProperties, bool HasOptionalLayoutGroups, bool HasPaintState,
        bool HasPercentages);
}
