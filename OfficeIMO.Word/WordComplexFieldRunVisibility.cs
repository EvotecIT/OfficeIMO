using System.Runtime.CompilerServices;
using DocumentFormat.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Tracks which run content is visible while walking a paragraph's complex fields.
    /// </summary>
    internal sealed class WordComplexFieldRunVisibility {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private static readonly AsyncLocal<Dictionary<OfficeXmlNode, Dictionary<OfficeXmlNode, FieldState>>?> ConversionPrefixes = new();
        private static readonly ConditionalWeakTable<object, Dictionary<OfficeXmlNode, StoryIndex>> StoryIndexes = new();
        private static readonly ConditionalWeakTable<object, Dictionary<OfficeXmlNode, FragmentPrefix>> FragmentPrefixes = new();
        private FieldState? _state;

        internal sealed class FieldState {
            internal FieldState(FieldState? parent, bool isResult, OfficeXmlNode beginMarker) {
                Parent = parent;
                IsResult = isResult;
                BeginMarker = beginMarker;
                HiddenCount = (parent?.HiddenCount ?? 0) + (isResult ? 0 : 1);
            }

            internal FieldState? Parent { get; }
            internal bool IsResult { get; }
            internal OfficeXmlNode BeginMarker { get; }
            internal int HiddenCount { get; }
        }

        internal WordComplexFieldRunVisibility(FieldState? state = null) => _state = state;

        internal FieldState? CurrentState => _state;
        internal bool IsVisible => (_state?.HiddenCount ?? 0) == 0;
        internal bool HasOpenField => _state != null;

        /// <summary>Field state before each paragraph of the stories one conversion has read.</summary>
        internal sealed class ConversionCache {
            internal Dictionary<OfficeXmlNode, Dictionary<OfficeXmlNode, FieldState>> Prefixes { get; } = new();
        }

        internal static IDisposable BeginConversionScope() => BeginConversionScope(new ConversionCache());

        /// <summary>
        /// Makes <paramref name="cache"/> current, so a conversion that runs in steps, such as an
        /// iterator that can't keep a scope open across its yields, reuses what earlier steps read.
        /// </summary>
        internal static IDisposable BeginConversionScope(ConversionCache cache) {
            Dictionary<OfficeXmlNode, Dictionary<OfficeXmlNode, FieldState>>? previous = ConversionPrefixes.Value;
            ConversionPrefixes.Value = cache.Prefixes;
            return new ConversionScope(previous);
        }

        internal static WordComplexFieldRunVisibility ForParagraph(OfficeXmlNode paragraph) {
            if (IdentityOwner(paragraph) is { } owner && FragmentPrefixes.TryGetValue(owner, out var fragments) &&
                fragments.TryGetValue(paragraph, out FragmentPrefix? prefix))
                return new WordComplexFieldRunVisibility(prefix.State);

            OfficeXmlNode textBox = paragraph.Ancestors().FirstOrDefault(node => node.Is(W, "txbxContent"));
            OfficeXmlNode story = textBox;
            if (story.IsNone) {
                story = paragraph;
                foreach (OfficeXmlNode ancestor in paragraph.Ancestors()) {
                    story = ancestor;
                    if (ancestor.NamespaceId == W && ancestor.LocalName is "footnote" or "endnote" or "hdr" or "ftr" or "comment")
                        break;
                }
            }
            bool isTextBoxStory = !textBox.IsNone;
            Dictionary<OfficeXmlNode, Dictionary<OfficeXmlNode, FieldState>>? cache = ConversionPrefixes.Value;
            if (cache != null) {
                if (!cache.TryGetValue(story, out Dictionary<OfficeXmlNode, FieldState>? prefixes)) {
                    prefixes = BuildStoryPrefixes(story, isTextBoxStory);
                    cache.Add(story, prefixes);
                }
                return prefixes.TryGetValue(paragraph, out FieldState? state)
                    ? new WordComplexFieldRunVisibility(state) : new WordComplexFieldRunVisibility();
            }

            if (StoryIndex.TryGetPrefix(story, isTextBoxStory, paragraph, out FieldState? indexedPrefix))
                return new WordComplexFieldRunVisibility(indexedPrefix);

            var visibility = new WordComplexFieldRunVisibility();
            foreach (OfficeXmlNode earlier in EnumerateStoryParagraphs(story, isTextBoxStory)) {
                if (earlier == paragraph) break;
                visibility.ObserveParagraphMarkers(earlier);
            }
            return visibility;
        }

        private static object? IdentityOwner(OfficeXmlNode node) => node.Tree ?? node.SdkElement;

        private static IEnumerable<OfficeXmlNode> EnumerateStoryParagraphs(OfficeXmlNode story, bool isTextBoxStory) {
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(story)) {
                if (WordParagraph.IsStoryParagraph(node) && (isTextBoxStory || !node.Ancestors().Any(parent => parent.Is(W, "txbxContent"))))
                    yield return node;
            }
        }

        // Outside a conversion, a caller such as one reading every paragraph's runs asks for many
        // paragraphs of the same story, and walking the story's earlier paragraphs each time made
        // that quadratic. Each story in a document part keeps the field state before every
        // paragraph it has walked to, and continues the walk from there when asked about a later
        // one, so a caller that edits between reads pays no more than the walk it replaced. The
        // index is dropped when any element of the part is inserted or removed, which is how every
        // edit of runs, fields, revisions and paragraphs reaches the tree. (Changing an existing
        // field character's type in place, which nothing here does, raises no such event.)
        private sealed class StoryIndex {
            private readonly OpenXmlElementContext? _context;
            private readonly OfficeXmlTree? _tree;
            private readonly int _version;
            private readonly Dictionary<OfficeXmlNode, FieldState?> _prefixes = new();
            private readonly WordComplexFieldRunVisibility _walk = new();
            private IEnumerator<OfficeXmlNode>? _remaining;
            private bool _isCurrent = true;

            private StoryIndex(OfficeXmlNode story, bool isTextBoxStory, OpenXmlElementContext? context) {
                _context = context;
                _tree = story.Tree;
                _version = _tree?.Version ?? 0;
                _remaining = EnumerateStoryParagraphs(story, isTextBoxStory).GetEnumerator();
                if (_context != null) {
                    _context.ElementInserted += OnChanged;
                    _context.ElementRemoved += OnChanged;
                }
            }

            internal static bool TryGetPrefix(OfficeXmlNode story, bool isTextBoxStory, OfficeXmlNode paragraph, out FieldState? prefix) {
                if (IdentityOwner(story) is not { } identity) {
                    prefix = null;
                    return false;
                }
                var stories = StoryIndexes.GetValue(identity, _ => new Dictionary<OfficeXmlNode, StoryIndex>());
                if (!stories.TryGetValue(story, out StoryIndex? index) || !index._isCurrent || (index._tree?.Version ?? 0) != index._version) {
                    OpenXmlElementContext? context = null;
                    if (story.IsSdk) {
                        // Only a story inside an existing SDK part reports its edits. Detached content is walked.
                        OfficeXmlNode root = story.Ancestors().LastOrDefault();
                        if (root.IsNone) root = story;
                        context = (root.SdkElement as OpenXmlPartRootElement)?.OpenXmlElementContext;
                        if (context == null) {
                            prefix = null;
                            return false;
                        }
                    }
                    index?._remaining?.Dispose();
                    index = new StoryIndex(story, isTextBoxStory, context);
                    stories[story] = index;
                }
                return index.TryGetPrefix(paragraph, out prefix);
            }

            private bool TryGetPrefix(OfficeXmlNode paragraph, out FieldState? prefix) {
                if (_prefixes.TryGetValue(paragraph, out prefix)) return true;
                while (_remaining != null && _remaining.MoveNext()) {
                    OfficeXmlNode next = _remaining.Current;
                    FieldState? state = _walk.CurrentState;
                    _prefixes[next] = state;
                    _walk.ObserveParagraphMarkers(next);
                    if (next == paragraph) {
                        prefix = state;
                        return true;
                    }
                }

                _remaining?.Dispose();
                _remaining = null;
                prefix = null;
                return false;
            }

            private void OnChanged(object? sender, ElementEventArgs e) {
                _isCurrent = false;
                _remaining?.Dispose();
                _remaining = null;
                _context!.ElementInserted -= OnChanged;
                _context.ElementRemoved -= OnChanged;
            }
        }

        /// <summary>Tests an instruction's visibility in its containing field and source story.</summary>
        internal static bool IsVisibleBefore(OfficeXmlNode element) {
            OfficeXmlNode paragraph = element.Ancestor(W, "p");
            if (paragraph.IsNone || IsInIgnoredRevisionContainer(element)) return false;
            WordComplexFieldRunVisibility visibility = ForParagraph(paragraph);
            foreach (OfficeXmlNode preceding in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                if (preceding == element) return visibility.IsVisible;
                if (preceding.Is(W, "fldChar") && IsObservedFieldMarker(preceding, paragraph)) visibility.Observe(preceding);
            }
            return false;
        }

        /// <summary>Retains the source story's field state on detached pagination fragments.</summary>
        internal static void PreserveFragmentContext(OfficeXmlNode source, OfficeXmlNode before, OfficeXmlNode after, OfficeXmlNode boundary) {
            WordComplexFieldRunVisibility visibility = ForParagraph(source);
            RememberFragment(before, visibility.CurrentState);
            foreach (OfficeXmlNode element in WordFieldInventory.EnumerateFieldContent(source)) {
                if (element == boundary) break;
                if (element.Is(W, "fldChar") && IsObservedFieldMarker(element, source)) visibility.Observe(element);
            }
            RememberFragment(after, visibility.CurrentState);
        }

        private static void RememberFragment(OfficeXmlNode fragment, FieldState? state) {
            object owner = IdentityOwner(fragment)!;
            FragmentPrefixes.GetValue(owner, _ => new Dictionary<OfficeXmlNode, FragmentPrefix>())[fragment] = new FragmentPrefix(state);
        }

        private sealed class FragmentPrefix {
            internal FragmentPrefix(FieldState? state) => State = state;
            internal FieldState? State { get; }
        }

        private static Dictionary<OfficeXmlNode, FieldState> BuildStoryPrefixes(OfficeXmlNode story, bool isTextBoxStory) {
            var prefixes = new Dictionary<OfficeXmlNode, FieldState>();
            var visibility = new WordComplexFieldRunVisibility();
            foreach (OfficeXmlNode paragraph in EnumerateStoryParagraphs(story, isTextBoxStory)) {
                if (visibility.CurrentState is { } state) prefixes[paragraph] = state;
                visibility.ObserveParagraphMarkers(paragraph);
            }
            return prefixes;
        }

        internal void ObserveParagraphMarkers(OfficeXmlNode paragraph) {
            foreach (OfficeXmlNode marker in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                if (marker.Is(W, "fldChar") && IsObservedFieldMarker(marker, paragraph)) Observe(marker);
            }
        }

        private static bool IsObservedFieldMarker(OfficeXmlNode marker, OfficeXmlNode paragraph) {
            OfficeXmlNode run = marker.Ancestor(W, "r");
            if (run.IsNone) return false;
            for (OfficeXmlNode parent = marker.Parent; parent != paragraph; parent = parent.Parent) {
                if (parent.NamespaceId == W && parent.LocalName is "r" or "hyperlink" or "fldSimple" or "sdt" or "sdtContent"
                    or "customXml" or "smartTag" or "dir" or "bdo" or "ins" or "moveTo") continue;
                if (parent.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility &&
                    parent.LocalName is "AlternateContent" or "Choice" or "Fallback") continue;
                return false;
            }
            return !IsInIgnoredRevisionContainer(paragraph);
        }

        // Deleted and moved-from runs do not affect the fields in the visible story.
        private static bool IsInIgnoredRevisionContainer(OfficeXmlNode node) =>
            node.Ancestors().Any(ancestor => ancestor.NamespaceId == W && ancestor.LocalName is "del" or "moveFrom");

        private sealed class ConversionScope : IDisposable {
            private readonly Dictionary<OfficeXmlNode, Dictionary<OfficeXmlNode, FieldState>>? _previous;
            internal ConversionScope(Dictionary<OfficeXmlNode, Dictionary<OfficeXmlNode, FieldState>>? previous) => _previous = previous;
            public void Dispose() => ConversionPrefixes.Value = _previous;
        }

        /// <summary>Projects the local cached result when a field continues into another paragraph.</summary>
        internal static void InsertOpenFieldResultRuns(WordDocument document, OfficeXmlNode paragraph,
            IEnumerable<OfficeXmlNode> sourceRuns, IReadOnlyList<int> positions, List<WordParagraph> paragraphs) {
            WordComplexFieldRunVisibility visibility = ForParagraph(paragraph);
            using var content = WordFieldInventory.EnumerateFieldContent(paragraph).GetEnumerator();
            var results = new List<WordParagraph>();
            int start = positions[0];
            int cursor = start;
            int index = 0;
            foreach (OfficeXmlNode source in sourceRuns) {
                int position = positions[index++];
                if (!visibility.AdvanceToRun(paragraph, source, content)) break;
                // The story cursor observes this run's markers as it advances to the next source.
                var runVisibility = new WordComplexFieldRunVisibility(visibility.CurrentState);
                OfficeXmlNode visible = runVisibility.GetVisibleRun(source, out var sourceChildren);
                if (visible.IsNone) continue;

                while (cursor < position) results.Add(paragraphs[cursor++]);
                WordParagraph run = WordParagraph.Wrap(document, paragraph, source);
                if (visible != source) run.VisibleRunNode = visible;
                run.VisibleRunSourceChildren = sourceChildren;
                results.Add(run);
            }
            if (results.Count == 0) return;
            while (cursor < paragraphs.Count) results.Add(paragraphs[cursor++]);
            paragraphs.RemoveRange(start, paragraphs.Count - start);
            paragraphs.AddRange(results);
        }

        internal static IEnumerable<OfficeXmlNode> EnumerateResultChildren(IEnumerable<OfficeXmlNode> runs, bool simpleField = false) {
            var visibility = new WordComplexFieldRunVisibility();
            foreach (OfficeXmlNode run in runs) {
                foreach (OfficeXmlNode child in run.SelectedChildren()) {
                    if (child.Is(W, "fldChar")) {
                        bool wasOpen = visibility.HasOpenField;
                        visibility.Observe(child);
                        if (wasOpen && !visibility.HasOpenField && !simpleField) yield break;
                    } else if ((simpleField || visibility.HasOpenField) && visibility.IsVisible) {
                        yield return child;
                    }
                }
            }
        }

        internal static OfficeXmlNode FindOuterEnd(IEnumerable<OfficeXmlNode> runs, out bool hasSeparator) {
            var visibility = new WordComplexFieldRunVisibility();
            foreach (OfficeXmlNode run in runs) {
                foreach (OfficeXmlNode marker in run.SelectedChildren()) {
                    if (!marker.Is(W, "fldChar")) continue;
                    FieldState? before = visibility.CurrentState;
                    visibility.Observe(marker);
                    if (before != null && !visibility.HasOpenField) {
                        hasSeparator = before.IsResult;
                        return marker;
                    }
                }
            }
            hasSeparator = false;
            return default;
        }

        internal static WordComplexFieldRunVisibility BeforeRun(OfficeXmlNode paragraph, OfficeXmlNode run) {
            WordComplexFieldRunVisibility visibility = ForParagraph(paragraph);
            using var content = WordFieldInventory.EnumerateFieldContent(paragraph).GetEnumerator();
            visibility.AdvanceToRun(paragraph, run, content);
            return visibility;
        }

        private bool AdvanceToRun(OfficeXmlNode paragraph, OfficeXmlNode run, IEnumerator<OfficeXmlNode> content) {
            while (content.MoveNext()) {
                OfficeXmlNode preceding = content.Current;
                if (preceding == run) return true;
                if (preceding.Is(W, "fldChar") && IsObservedFieldMarker(preceding, paragraph)) Observe(preceding);
            }
            return false;
        }

        internal OfficeXmlNode GetVisibleRun(OfficeXmlNode source) => GetVisibleRun(source, out _);

        internal OfficeXmlNode GetVisibleRun(OfficeXmlNode source, out IReadOnlyList<OfficeXmlNode>? visibleSourceChildren) {
            visibleSourceChildren = null;
            if (source.Child(W, "fldChar").IsNone) return IsVisible ? source : default;

            OfficeXmlNode factory = source.IsSdk ? source.Parent : OfficeXmlNode.None;
            OfficeXmlNode visible = factory.CreateElement(W, "r");
            var sources = new List<OfficeXmlNode>();
            bool hasContent = false;
            foreach (OfficeXmlNode child in source.SelectedChildren()) {
                if (child.Is(W, "fldChar")) {
                    Observe(child);
                } else if (child.Is(W, "rPr")) {
                    visible.Append(child.Clone());
                    sources.Add(child);
                } else if (IsVisible && !child.Is(W, "instrText")) {
                    visible.Append(child.Clone());
                    sources.Add(child);
                    hasContent = true;
                }
            }

            if (hasContent) visibleSourceChildren = sources;
            return hasContent ? visible : default;
        }

        internal void ObserveDescendantRuns(OfficeXmlNode container) {
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(container)) {
                if (node.Is(W, "r") && !IsInIgnoredRevisionContainer(node)) GetVisibleRun(node);
            }
        }

        private void Observe(OfficeXmlNode marker) {
            switch (marker.WAttr("fldCharType")) {
                case "begin": _state = new FieldState(_state, false, marker); break;
                case "separate" when _state != null: _state = new FieldState(_state.Parent, true, _state.BeginMarker); break;
                case "end" when _state != null: _state = _state.Parent; break;
            }
        }
    }
}
