using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    internal static partial class WordDocumentTraversal {
        private const int MaximumListNestingDepth = 128;
        /// <summary>
        /// Builds portable marker details for all effective list paragraphs in the document.
        /// </summary>
        internal static Dictionary<WordParagraph, ResolvedListMarker> BuildResolvedListMarkers(WordDocument document,
            CancellationToken cancellationToken = default) =>
            BuildResolvedListMarkers(document, EnumerateListStories(document), cancellationToken);

        private static Dictionary<WordParagraph, ResolvedListMarker> BuildResolvedListMarkers(WordDocument document,
            IEnumerable<IEnumerable<OfficeXmlNode>> stories, CancellationToken cancellationToken) {
            Dictionary<WordParagraph, ResolvedListMarker> result = new(ParagraphReferenceComparer.Instance);
            VisitListMarkers(document, stories, cancellationToken, (paragraph, marker) => result[paragraph] = marker);
            return result;
        }

        // Conversion can retain the paragraph text when the generated labels no longer fit.
        // Stop numbering the whole tail so removing a label cannot renumber later markers.
        internal static int LimitConvertedListMarkers(WordDocument document) =>
            VisitListMarkers(document, EnumerateListStories(document), default, collect: null,
                omit: paragraph => paragraph.SetListNumbering(0, 0));

        private static int VisitListMarkers(WordDocument document, IEnumerable<IEnumerable<OfficeXmlNode>> stories,
            CancellationToken cancellationToken, Action<WordParagraph, ResolvedListMarker>? collect,
            Action<WordParagraph>? omit = null) {
            int totalMarkerCharacters = 0, omitted = 0;
            VisitListCounters(document, cancellationToken, (paragraph, info, index, counters, formats) => {
                if (omitted != 0 && omit != null) {
                    omit(paragraph);
                    omitted++;
                    return;
                }
                string rawMarker = !info.MarkerVisible ? string.Empty : info.PictureBulletId.HasValue ? "•"
                    : info.Ordered || info.NumberFormat == WordNumberFormat.None ? BuildMarker(info.Level, index, counters, formats, info.LevelText, info.LegalNumbering)
                    : info.LevelText ?? "•";
                if (rawMarker.Length > MaximumListMarkerLength) throw ListMarkerLengthExceeded();
                (string marker, bool useTextFont) = OfficeTextListMarkerNormalizer.Normalize(rawMarker, info.MarkerFontFamily);
                if (marker.Length > MaximumDocumentListMarkerCharacters - totalMarkerCharacters) {
                    if (omit == null)
                        throw new InvalidDataException("Word generated list markers exceed the supported document character budget.");
                    omit(paragraph);
                    omitted++;
                    return;
                }
                totalMarkerCharacters += marker.Length;
                collect?.Invoke(paragraph, new ResolvedListMarker(info, index, marker, useTextFont));
            }, stories);
            return omitted;
        }

        /// <summary>
        /// Builds a lookup of list numeric indices for all paragraphs in the document.
        /// The returned index is the number of the item at its nesting level,
        /// accounting for continuation and explicit restarts in each document story.
        /// </summary>
        public static Dictionary<WordParagraph, (int Level, int Index)> BuildListIndices(WordDocument document) {
            Dictionary<WordParagraph, (int, int)> result = new(ParagraphReferenceComparer.Instance);
            VisitListCounters(document, default, (paragraph, info, index, _, _) => result[paragraph] = (info.Level, index));
            return result;
        }

        private static void VisitListCounters(WordDocument document, CancellationToken cancellationToken,
            Action<WordParagraph, ListInfo, int, Dictionary<int, long>, Dictionary<int, WordNumberFormat?>> visit,
            IEnumerable<IEnumerable<OfficeXmlNode>>? stories = null) {
            WordListNumberingResolver.StyleCatalog catalog = GetActiveListNumberingCatalog(document)
                ?? WordListNumberingResolver.CreateStyleCatalog(document);
            foreach (IEnumerable<OfficeXmlNode> story in stories ?? EnumerateListStories(document)) {
                // A numbering instance selects formatting and optional restarts. Instances
                // sharing an abstract definition otherwise advance one story-local sequence.
                var states = new Dictionary<(bool IsDefinition, int Id), ListCounterState>();
                foreach (OfficeXmlNode node in story) {
                    cancellationToken.ThrowIfCancellationRequested();
                    bool listed = WordListNumberingResolver.TryResolve(node, document,
                        out WordListNumberingResolver.ResolvedNumbering numbering, catalog, cancellationToken);
                    var revision = ListRevision.None;
                    if (WordOwnedParagraphs.IncludesDeletedRevisions && node.Child(WordXml.W, "pPr").Child(WordXml.W, "pPrChange").Exists) {
                        bool wasListed = WordListNumberingResolver.TryResolveBeforeRevision(node, document, catalog,
                            out WordListNumberingResolver.ResolvedNumbering previous, cancellationToken);
                        if (listed) revision = wasListed ? ListRevision.None : ListRevision.Added;
                        else if (wasListed) {
                            // A markup view still shows the number a tracked change removed, and the list counts it.
                            revision = ListRevision.Removed;
                            numbering = previous;
                            listed = true;
                        }
                    }
                    if (!listed) continue;
                    // Most paragraphs are not in a list, so only list paragraphs get a paragraph object.
                    WordParagraph paragraph = WordParagraph.Wrap(document, node);
                    ListInfo? resolved = GetListInfo(paragraph, numbering, catalog.ListDefinitions);
                    if (!resolved.HasValue) continue;
                    ListInfo info = revision == ListRevision.None ? resolved.Value : resolved.Value.WithRevision(revision);
                    int level = info.Level;
                    if (level < 0 || level >= MaximumListNestingDepth)
                        throw new System.IO.InvalidDataException($"The Word list level {level} exceeds the {MaximumListNestingDepth}-level traversal limit.");
                    catalog.ListDefinitions.TryGetValue(numbering.NumberId, out ListNumberingDefinition? definition);
                    var key = definition?.AbstractNumberId is int id ? (true, id) : (false, numbering.NumberId);
                    if (!states.TryGetValue(key, out ListCounterState? state)) states.Add(key, state = new ListCounterState());
                    // A paragraph that was moved away still shows the number it had, but the list goes on without it.
                    Dictionary<int, long>? unmoved = node.Child(WordXml.W, "pPr").Child(WordXml.W, "rPr").Child(WordXml.W, "moveFrom").Exists
                        ? new Dictionary<int, long>(state.Indices) : null;
                    foreach (int deeper in state.Indices.Keys.ToArray()) {
                        if (deeper <= level) continue;
                        int? restart = definition != null && definition.Levels.TryGetValue(deeper, out ListLevelDefinition deeperDefinition)
                            ? deeperDefinition.RestartLevel : null;
                        int trigger = restart > 0 && restart <= deeper ? restart.Value - 1 : deeper - 1;
                        if (restart != 0 && level <= trigger) {
                            state.Indices.Remove(deeper);
                        }
                    }
                    // Parent placeholders use this instance's effective formats, even
                    // when a parent was last numbered through a different instance.
                    state.Formats.Clear();
                    if (definition != null) foreach (var pair in definition.Levels)
                        state.Formats[pair.Key] = pair.Value.NumberFormat;
                    for (int parent = 0; parent < level; parent++) {
                        if (!state.Indices.ContainsKey(parent)) {
                            int start = definition != null && definition.Levels.TryGetValue(parent, out ListLevelDefinition parentDefinition)
                                ? parentDefinition.Start : 1;
                            // Word consumes skipped parents at their start value.
                            state.Indices[parent] = (long)start + 1;
                        }
                    }
                    bool firstUse = state.SeenInstanceLevels.Add((numbering.NumberId, level));
                    bool explicitRestart = firstUse && definition?.StartOverrides.ContainsKey(level) == true;
                    if (explicitRestart) state.Indices[level] = info.Start;
                    else if (!state.Indices.ContainsKey(level)) {
                        // After a parent advances, use the abstract start. An instance's
                        // explicit restart applies once, rather than to every later sublist.
                        state.Indices[level] = definition != null && definition.Levels.TryGetValue(level, out ListLevelDefinition levelDefinition)
                            ? levelDefinition.Start : info.Start;
                    }
                    state.Formats[level] = info.NumberFormat;
                    long next = state.Indices[level];
                    if (next > int.MaxValue || next < int.MinValue)
                        throw new System.IO.InvalidDataException("The list counter exceeds the supported 32-bit index range.");
                    int current = (int)next;
                    state.Indices[level] = next + 1;
                    visit(paragraph, info, current, state.Indices, state.Formats);
                    if (unmoved == null) continue;
                    if (firstUse) state.SeenInstanceLevels.Remove((numbering.NumberId, level));
                    state.Indices.Clear();
                    foreach (KeyValuePair<int, long> index in unmoved) state.Indices[index.Key] = index.Value;
                }
            }
        }

        private sealed class ListCounterState {
            internal Dictionary<int, long> Indices { get; } = new();
            internal Dictionary<int, WordNumberFormat?> Formats { get; } = new();
            internal HashSet<(int NumberId, int Level)> SeenInstanceLevels { get; } = new();
        }
    }
}
