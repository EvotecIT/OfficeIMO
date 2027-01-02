using AngleSharp.Dom;

namespace OfficeIMO.Html;

public static partial class HtmlResourcePipeline {
    private sealed class CssImportReference {
        internal CssImportReference(int start, int end, string source, string conditionText, int sourceStart, int sourceEnd) {
            Start = start;
            End = end;
            Source = source;
            ConditionText = conditionText;
            SourceStart = sourceStart;
            SourceEnd = sourceEnd;
        }

        internal int Start { get; }
        internal int End { get; }
        internal string Source { get; }
        internal string ConditionText { get; }
        internal int SourceStart { get; }
        internal int SourceEnd { get; }
    }

    private sealed class SourceRange {
        internal SourceRange(int start, int end) {
            Start = start;
            End = end;
        }

        internal int Start { get; }
        internal int End { get; }
    }

    private sealed class CssStringUrlReference {
        internal CssStringUrlReference(int start, int end, int sourceStart, string source) {
            Start = start;
            End = end;
            SourceStart = sourceStart;
            Source = source;
        }

        internal int Start { get; }
        internal int End { get; }
        internal int SourceStart { get; }
        internal string Source { get; }
    }

    private sealed class CssCustomPropertyDefinition {
        internal CssCustomPropertyDefinition(string source, string selector, int declarationStart, int localDeclarationStart, bool hasUrl, bool isImportant, IReadOnlyList<string> aliases, bool isInline, IElement? sourceOwner, string valueText, string? fallbackAlias, bool isInLayeredSheet) {
            Source = source;
            Selector = selector;
            DeclarationStart = declarationStart;
            LocalDeclarationStart = localDeclarationStart;
            HasUrl = hasUrl;
            IsImportant = isImportant;
            Aliases = aliases;
            IsInline = isInline;
            SourceOwner = sourceOwner;
            ValueText = valueText;
            FallbackAlias = fallbackAlias;
            IsInLayeredSheet = isInLayeredSheet;
        }

        internal string Source { get; }
        internal string Selector { get; }
        internal int DeclarationStart { get; }
        internal int LocalDeclarationStart { get; }
        internal bool HasUrl { get; }
        internal bool IsImportant { get; }
        internal IReadOnlyList<string> Aliases { get; }
        internal bool IsInline { get; }
        internal IElement? SourceOwner { get; }
        internal string ValueText { get; }
        internal string? FallbackAlias { get; }
        internal bool IsInLayeredSheet { get; }
        internal bool IsInheritedKeyword => string.Equals(ValueText, "inherit", StringComparison.OrdinalIgnoreCase)
            || string.Equals(ValueText, "unset", StringComparison.OrdinalIgnoreCase);
        internal bool IsCssWideInvalidatingKeyword => string.Equals(ValueText, "initial", StringComparison.OrdinalIgnoreCase)
            || string.Equals(ValueText, "revert", StringComparison.OrdinalIgnoreCase)
            || string.Equals(ValueText, "revert-layer", StringComparison.OrdinalIgnoreCase);
    }

    // State of one var() lookup. Many paths can lead to the same property, so each property is followed once
    // per element and depth. The depth belongs to the key because it decides how far the walk may still go.
    private sealed class CssCustomPropertyWalk {
        private readonly HashSet<(string Name, IElement? Element, string Selector, int Depth)> _followed = new();
        private readonly Dictionary<(string Name, IElement? Element, string Selector, int Depth), bool> _resolved = new();

        // The properties on the current path, which stop a property from referring to itself.
        internal HashSet<string> Path { get; } = new(StringComparer.Ordinal);

        internal bool TryFollow(string name, IElement? element, string selector, int depth) =>
            _followed.Add((name, element, selector, depth));

        internal bool TryGetResolved(string name, IElement? element, string selector, int depth, out bool resolved) =>
            _resolved.TryGetValue((name, element, selector, depth), out resolved);

        internal void SetResolved(string name, IElement? element, string selector, int depth, bool resolved) =>
            _resolved[(name, element, selector, depth)] = resolved;
    }
}
