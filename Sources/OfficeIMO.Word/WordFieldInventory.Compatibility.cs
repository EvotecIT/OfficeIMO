using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static partial class WordFieldInventory {
    private static readonly char[] CompatibilityListSeparators = { ' ', '\t', '\r', '\n' };

    // Walk the story in document order without entering opaque markup.
    internal static FieldContentSequence EnumerateFieldContent(OfficeXmlNode root, bool reserveInactiveCompatibilityIds = false) =>
        new(root, reserveInactiveCompatibilityIds);

    /// <summary>Continues the walk of the whole part after <paramref name="node"/>, starting with the elements inside it.</summary>
    internal static FieldContentSequence EnumerateFieldContentAfter(OfficeXmlNode node) => new(node, false, resume: true);

    /// <summary>The elements <see cref="EnumerateFieldContent"/> reads. A <c>foreach</c> over the sequence allocates nothing.</summary>
    internal readonly struct FieldContentSequence(OfficeXmlNode root, bool reserveInactiveCompatibilityIds, bool resume = false) : IEnumerable<OfficeXmlNode> {
        private readonly OfficeXmlNode _root = root;
        private readonly bool _reserveInactiveCompatibilityIds = reserveInactiveCompatibilityIds;
        private readonly bool _resume = resume;

        public Enumerator GetEnumerator() => new(_root, _reserveInactiveCompatibilityIds, _resume);
        IEnumerator<OfficeXmlNode> IEnumerable<OfficeXmlNode>.GetEnumerator() => GetEnumerator();
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

        internal struct Enumerator(OfficeXmlNode root, bool reserveInactiveCompatibilityIds, bool resume) : IEnumerator<OfficeXmlNode> {
            private const int Mc = OfficeXmlNamespaces.MarkupCompatibility;
            // A resumed walk has no root to stop at, so it ends with the part.
            private OfficeXmlNode _root = resume ? default : root;
            private bool _started = resume;

            public OfficeXmlNode Current { get; private set; } = resume ? root : default;
            readonly object System.Collections.IEnumerator.Current => Current;

            public bool MoveNext() {
                OfficeXmlNode node;
                if (_started) {
                    if (Current.IsNone) return false;
                    node = After(Current, Current.FirstChild);
                } else {
                    _started = true;
                    node = First();
                }
                while (node.Exists) {
                    OfficeXmlNode next = default;
                    if (!reserveInactiveCompatibilityIds && node.Is(Mc, "AlternateContent")) {
                        next = WordAlternateContentResolver.SelectBranch(node).FirstChild;
                    } else if (!reserveInactiveCompatibilityIds && IsIgnorableMarkup(node, out bool processContent)) {
                        if (processContent) next = node.FirstChild;
                    } else if (node.LocalName != "extLst") {
                        break;
                    }
                    node = After(node, next);
                }
                Current = node;
                return node.Exists;
            }

            private OfficeXmlNode First() {
                if (!reserveInactiveCompatibilityIds && IsIgnorableMarkup(_root, out bool processRoot)) {
                    if (!processRoot) return default;
                } else if (_root.LocalName == "extLst") {
                    return default;
                }
                if (!reserveInactiveCompatibilityIds && _root.Is(Mc, "AlternateContent"))
                    _root = WordAlternateContentResolver.SelectBranch(_root);
                return _root.FirstChild;
            }

            private readonly OfficeXmlNode After(OfficeXmlNode node, OfficeXmlNode next) {
                for (OfficeXmlNode up = node; next.IsNone && up.Exists && up != _root; up = up.Parent) {
                    // Returning from a selected branch resumes after AlternateContent.
                    if (!reserveInactiveCompatibilityIds && (up.Is(Mc, "Choice") || up.Is(Mc, "Fallback"))) continue;
                    next = up.NextSibling;
                }
                return next;
            }

            public readonly void Reset() => throw new NotSupportedException();
            public readonly void Dispose() { }
        }
    }

    private static bool IsIgnorableMarkup(OfficeXmlNode node, out bool processContent) {
        processContent = false;
        if (node.NamespaceId != OfficeXmlNamespaces.None) return false;
        string namespaceUri = node.NamespaceUri;
        if (namespaceUri.Length == 0 || WordAlternateContentResolver.IsSupportedExtensionNamespace(namespaceUri)) return false;

        bool ignorable = false;
        for (OfficeXmlNode scope = node; scope.Exists; scope = scope.Parent) {
            if (!ignorable) ignorable = MatchesCompatibilityDirective(scope, "Ignorable", namespaceUri, null);
            if (!processContent) processContent = MatchesCompatibilityDirective(scope, "ProcessContent", namespaceUri, node.LocalName);
            if (ignorable && processContent) break;
        }
        return ignorable;
    }

    private static bool MatchesCompatibilityDirective(OfficeXmlNode scope, string directive, string namespaceUri, string? localName) {
        string? names = scope.Attribute(OfficeXmlNamespaces.MarkupCompatibility, directive);
        if (string.IsNullOrEmpty(names)) return false;
        foreach (string name in names!.Split(CompatibilityListSeparators, StringSplitOptions.RemoveEmptyEntries)) {
            string prefix = name;
            if (localName != null) {
                int separator = name.IndexOf(':');
                if (separator <= 0) continue;
                string target = name.Substring(separator + 1);
                if (target != "*" && target != localName) continue;
                prefix = name.Substring(0, separator);
            }

            // Resolve the directive where it was declared, even if the prefix was rebound below it.
            if (scope.LookupNamespace(prefix) == namespaceUri) return true;
        }
        return false;
    }
}
