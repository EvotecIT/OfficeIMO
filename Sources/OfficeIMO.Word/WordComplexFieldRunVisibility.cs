using System.Runtime.CompilerServices;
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
        /// <summary>The fields open where the visible content of the last run begins. A run can also hold markers before it.</summary>
        internal FieldState? ContentState { get; private set; }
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

        internal static WordComplexFieldRunVisibility ForParagraph(OfficeXmlNode paragraph) => new(StateBefore(paragraph));

        /// <summary>The fields open in the paragraph's story where the paragraph starts, or null when none is.</summary>
        internal static FieldState? StateBefore(OfficeXmlNode paragraph) {
            if (IdentityOwner(paragraph) is { } owner && FragmentPrefixes.TryGetValue(owner, out var fragments) &&
                fragments.TryGetValue(paragraph, out FragmentPrefix? prefix))
                return prefix.State;

            OfficeXmlNode story = paragraph.Ancestor(W, "txbxContent");
            bool isTextBoxStory = !story.IsNone;
            if (!isTextBoxStory) {
                story = paragraph;
                foreach (OfficeXmlNode ancestor in paragraph.Ancestors()) {
                    story = ancestor;
                    if (ancestor.NamespaceId == W && ancestor.LocalName is "footnote" or "endnote" or "hdr" or "ftr" or "comment")
                        break;
                }
            }
            Dictionary<OfficeXmlNode, Dictionary<OfficeXmlNode, FieldState>>? cache = ConversionPrefixes.Value;
            if (cache != null) {
                if (!cache.TryGetValue(story, out Dictionary<OfficeXmlNode, FieldState>? prefixes)) {
                    prefixes = BuildStoryPrefixes(story, isTextBoxStory);
                    cache.Add(story, prefixes);
                }
                return prefixes.TryGetValue(paragraph, out FieldState? state) ? state : null;
            }

            if (StoryIndex.TryGetPrefix(story, isTextBoxStory, paragraph, out FieldState? indexedPrefix)) return indexedPrefix;

            var visibility = new WordComplexFieldRunVisibility();
            foreach (OfficeXmlNode earlier in EnumerateStoryParagraphs(story, isTextBoxStory)) {
                if (earlier == paragraph) break;
                visibility.ObserveParagraphMarkers(earlier);
            }
            return visibility.CurrentState;
        }

        private static object? IdentityOwner(OfficeXmlNode node) => node.Tree;

        private static IEnumerable<OfficeXmlNode> EnumerateStoryParagraphs(OfficeXmlNode story, bool isTextBoxStory) {
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(story)) {
                if (WordParagraph.IsStoryParagraph(node) && (isTextBoxStory || node.Ancestor(W, "txbxContent").IsNone))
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
            private readonly OfficeXmlTree? _tree;
            private readonly int _version;
            private readonly Dictionary<OfficeXmlNode, FieldState?> _prefixes = new();
            private readonly WordComplexFieldRunVisibility _walk = new();
            private IEnumerator<OfficeXmlNode>? _remaining;
            private bool _isCurrent = true;

            private StoryIndex(OfficeXmlNode story, bool isTextBoxStory) {
                _tree = story.Tree;
                _version = _tree?.Version ?? 0;
                _remaining = EnumerateStoryParagraphs(story, isTextBoxStory).GetEnumerator();
            }

            internal static bool TryGetPrefix(OfficeXmlNode story, bool isTextBoxStory, OfficeXmlNode paragraph, out FieldState? prefix) {
                if (IdentityOwner(story) is not { } identity) {
                    prefix = null;
                    return false;
                }
                var stories = StoryIndexes.GetValue(identity, _ => new Dictionary<OfficeXmlNode, StoryIndex>());
                if (!stories.TryGetValue(story, out StoryIndex? index) || !index._isCurrent || (index._tree?.Version ?? 0) != index._version) {
                    index?._remaining?.Dispose();
                    index = new StoryIndex(story, isTextBoxStory);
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

        }

        /// <summary>
        /// Tests an instruction's visibility in its containing field and source story. Deleted and moved-from
        /// content counts as hidden.
        /// </summary>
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

        /// <summary>
        /// The runs of a paragraph that hold content outside field codes, for review markup, which draws deleted and
        /// moved-from content too. A run's markers apply in order, so one that holds a field separator and then
        /// result text counts.
        /// </summary>
        internal static HashSet<OfficeXmlNode> GetVisibleReviewRuns(OfficeXmlNode paragraph) {
            var runs = new HashSet<OfficeXmlNode>();
            WordComplexFieldRunVisibility visibility = ForParagraph(paragraph);
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                if (node.Is(W, "fldChar")) {
                    // A form field without a result is drawn from the state its begin mark holds.
                    if (visibility.IsVisible && node.Child(W, "ffData").Exists) runs.Add(node.Parent);
                    if (IsObservedFieldMarker(node, paragraph, includeRevisionContent: true)) visibility.Observe(node);
                } else if (visibility.IsVisible && node.Parent.Is(W, "r") && !node.Is(W, "rPr") && !node.Is(W, "instrText") && !node.Is(W, "delInstrText")) {
                    runs.Add(node.Parent);
                }
            }
            return runs;
        }

        /// <summary>Retains the source story's field state on detached pagination fragments.</summary>
        internal static void PreserveFragmentContext(OfficeXmlNode source, OfficeXmlNode before, OfficeXmlNode after, OfficeXmlNode boundary) {
            WordComplexFieldRunVisibility visibility = ForParagraph(source);
            RememberFragment(before, source, visibility.CurrentState);
            foreach (OfficeXmlNode element in WordFieldInventory.EnumerateFieldContent(source)) {
                if (element == boundary) break;
                if (element.Is(W, "fldChar") && IsObservedFieldMarker(element, source)) visibility.Observe(element);
            }
            RememberFragment(after, source, visibility.CurrentState);
        }

        /// <summary>The story paragraph a detached pagination fragment was split from, or none for other elements.</summary>
        internal static OfficeXmlNode FragmentSource(OfficeXmlNode fragment) =>
            IdentityOwner(fragment) is { } owner && FragmentPrefixes.TryGetValue(owner, out var fragments) &&
            fragments.TryGetValue(fragment, out FragmentPrefix? prefix) ? prefix.Source : default;

        private static void RememberFragment(OfficeXmlNode fragment, OfficeXmlNode source, FieldState? state) {
            object owner = IdentityOwner(fragment)!;
            FragmentPrefixes.GetValue(owner, _ => new Dictionary<OfficeXmlNode, FragmentPrefix>())[fragment] = new FragmentPrefix(source, state);
        }

        private sealed class FragmentPrefix {
            internal FragmentPrefix(OfficeXmlNode source, FieldState? state) {
                Source = source;
                State = state;
            }

            internal OfficeXmlNode Source { get; }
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

        private static bool IsObservedFieldMarker(OfficeXmlNode marker, OfficeXmlNode paragraph, bool includeRevisionContent = false) {
            OfficeXmlNode run = marker.Ancestor(W, "r");
            if (run.IsNone) return false;
            for (OfficeXmlNode parent = marker.Parent; parent != paragraph; parent = parent.Parent) {
                if (parent.NamespaceId == W && parent.LocalName is "r" or "hyperlink" or "fldSimple" or "sdt" or "sdtContent"
                    or "customXml" or "smartTag" or "dir" or "bdo" or "ins" or "moveTo") continue;
                // Review markup draws deleted and moved-from runs, so their field markers count there.
                if (includeRevisionContent && parent.NamespaceId == W && parent.LocalName is "del" or "moveFrom") continue;
                if (parent.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility &&
                    parent.LocalName is "AlternateContent" or "Choice" or "Fallback") continue;
                return false;
            }
            return includeRevisionContent || !IsInIgnoredRevisionContainer(paragraph);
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
            var content = WordFieldInventory.EnumerateFieldContent(paragraph).GetEnumerator();
            var results = new List<WordParagraph>();
            int start = positions[0];
            int cursor = start;
            int index = 0;
            foreach (OfficeXmlNode source in sourceRuns) {
                int position = positions[index++];
                if (!visibility.AdvanceToRun(paragraph, source, ref content)) break;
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
            var content = WordFieldInventory.EnumerateFieldContent(paragraph).GetEnumerator();
            visibility.AdvanceToRun(paragraph, run, ref content);
            return visibility;
        }

        private bool AdvanceToRun(OfficeXmlNode paragraph, OfficeXmlNode run, ref WordFieldInventory.FieldContentSequence.Enumerator content) {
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
            ContentState = _state;
            if (source.Child(W, "fldChar").IsNone) return IsVisible ? source : default;

            OfficeXmlNode factory = OfficeXmlNode.None;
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
                    if (!hasContent) ContentState = _state;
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

        internal void Observe(OfficeXmlNode marker) {
            switch (marker.WAttr("fldCharType")) {
                case "begin": _state = new FieldState(_state, false, marker); break;
                case "separate" when _state != null: _state = new FieldState(_state.Parent, true, _state.BeginMarker); break;
                case "end" when _state != null: _state = _state.Parent; break;
            }
        }
    }
}
