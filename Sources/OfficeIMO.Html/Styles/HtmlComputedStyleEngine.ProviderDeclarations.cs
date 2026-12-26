using AngleSharp;
using AngleSharp.Css;
using AngleSharp.Css.Dom;

namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    // Provider metadata describes both retained shorthands and synthesized values.
    // Cache its dependency names for this operation, never across provider contexts.
    internal sealed class ProviderDeclarationQueryCache {
        // The related names depend only on the provider's declaration factory, which every document of a
        // configuration shares, so they are built once per factory rather than once per conversion.
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IDeclarationFactory, ProviderPropertyDependents> DependentsByFactory = new();
        private readonly Dictionary<IBrowsingContext, ProviderPropertyDependents> _contexts = new();

        internal ProviderDeclarationQuery For(ICssStyleDeclaration declaration) {
            IBrowsingContext? context = declaration.Parent?.Owner?.Context;
            if (context == null) return default;
            if (!_contexts.TryGetValue(context, out ProviderPropertyDependents? dependents)) {
                dependents = DependentsByFactory.GetValue(context.GetFactory<IDeclarationFactory>(), CreateDependents);
                _contexts.Add(context, dependents);
            }
            return new ProviderDeclarationQuery(dependents, declaration);
        }

        private static ProviderPropertyDependents CreateDependents(IDeclarationFactory factory) {
            string[] supported = SupportedProperties.ToArray();
            var dependents = new Dictionary<string, List<int>>(HtmlCssPropertyNameComparer.Instance);
            for (int index = 0; index < supported.Length; index++) {
                string name = supported[index];
                var names = new HashSet<string>(HtmlCssPropertyNameComparer.Instance) { name };
                DeclarationInfo info = factory.Create(name);
                // A longhand can be extracted from an explicitly retained shorthand.
                foreach (string shorthand in info.Shorthands) names.Add(shorthand);
                // A synthesized shorthand can consume nested shorthand families.
                var pending = new Stack<string>(info.Longhands);
                var visited = new HashSet<string>(HtmlCssPropertyNameComparer.Instance);
                while (pending.Count != 0) {
                    string child = pending.Pop();
                    if (!visited.Add(child)) continue;
                    names.Add(child);
                    foreach (string longhand in factory.Create(child).Longhands) pending.Push(longhand);
                }
                foreach (string related in names) {
                    if (!dependents.TryGetValue(related, out List<int>? indexes)) dependents.Add(related, indexes = new List<int>());
                    indexes.Add(index);
                }
            }
            return new ProviderPropertyDependents(supported, dependents);
        }
    }

    /// <summary>For each declared name, the supported properties (by index) that can take a value from it.</summary>
    internal sealed class ProviderPropertyDependents {
        internal ProviderPropertyDependents(string[] supported, Dictionary<string, List<int>> byDeclaredName) {
            Supported = supported;
            ByDeclaredName = byDeclaredName;
        }

        internal string[] Supported { get; }
        internal Dictionary<string, List<int>> ByDeclaredName { get; }
    }

    internal readonly struct ProviderDeclarationQuery {
        private readonly ProviderPropertyDependents? _dependents;
        private readonly ICssStyleDeclaration? _declaration;

        internal ProviderDeclarationQuery(ProviderPropertyDependents dependents, ICssStyleDeclaration declaration) {
            _dependents = dependents;
            _declaration = declaration;
        }

        /// <summary>
        /// The supported properties the declaration can give a value, in the order of the supported set: that
        /// order decides the cascade order of values the provider only synthesizes.
        /// </summary>
        internal IEnumerable<string> PossibleNames() {
            // Detached declarations lack a context for metadata; keep provider lookup.
            if (_dependents == null) return SupportedProperties;
            var indexes = new SortedSet<int>();
            foreach (ICssProperty property in _declaration!) {
                if (_dependents.ByDeclaredName.TryGetValue(property.Name, out List<int>? related)) indexes.UnionWith(related);
            }
            string[] supported = _dependents.Supported;
            return indexes.Select(index => supported[index]);
        }
    }
}
