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
            VisitListCounters(document, cancellationToken, (paragraph, item, original) => {
                if (omitted != 0 && omit != null) {
                    omit(paragraph);
                    omitted++;
                    return;
                }
                (string marker, bool useTextFont) = BuildItemMarker(item);
                ListInfo info = item.Info;
                int length = marker.Length;
                if (original is { } before && BuildItemMarker(before).Marker is { Length: > 0 } formerMarker && formerMarker != marker) {
                    info = info.WithFormer(new FormerListMarker(before.Info, formerMarker));
                    length += formerMarker.Length;
                }
                if (length > MaximumDocumentListMarkerCharacters - totalMarkerCharacters) {
                    if (omit == null)
                        throw new InvalidDataException("Word generated list markers exceed the supported document character budget.");
                    omit(paragraph);
                    omitted++;
                    return;
                }
                totalMarkerCharacters += length;
                collect?.Invoke(paragraph, new ResolvedListMarker(info, item.Index, marker, useTextFont));
            }, stories);
            return omitted;
        }

        private static (string Marker, bool UseTextFont) BuildItemMarker(ListItemCount item) {
            ListInfo info = item.Info;
            string marker = !info.MarkerVisible ? string.Empty : info.PictureBulletId.HasValue ? "\u2022"
                : info.Ordered || info.NumberFormat == WordNumberFormat.None ? BuildMarker(info.Level, item.Index, item.State.Indices, item.State.Formats, info.LevelText, info.LegalNumbering)
                : info.LevelText ?? "\u2022";
            if (marker.Length > MaximumListMarkerLength) throw ListMarkerLengthExceeded();
            return OfficeTextListMarkerNormalizer.Normalize(marker, info.MarkerFontFamily);
        }

        /// <summary>
        /// Builds a lookup of list numeric indices for all paragraphs in the document.
        /// The returned index is the number of the item at its nesting level,
        /// accounting for continuation and explicit restarts in each document story.
        /// </summary>
        public static Dictionary<WordParagraph, (int Level, int Index)> BuildListIndices(WordDocument document) {
            Dictionary<WordParagraph, (int, int)> result = new(ParagraphReferenceComparer.Instance);
            VisitListCounters(document, default, (paragraph, item, _) => result[paragraph] = (item.Info.Level, item.Index));
            return result;
        }

        /// <summary>
        /// Numbers the list paragraphs of each story. A markup view numbers them twice, as Word does: as they are now, without deleted
        /// paragraphs and those a change took out of a list, and as they were, without inserted ones and by their former lists. A
        /// paragraph that has both numbers is visited with both.
        /// </summary>
        private static void VisitListCounters(WordDocument document, CancellationToken cancellationToken,
            Action<WordParagraph, ListItemCount, ListItemCount?> visit, IEnumerable<IEnumerable<OfficeXmlNode>>? stories = null) {
            WordListNumberingResolver.StyleCatalog catalog = GetActiveListNumberingCatalog(document)
                ?? WordListNumberingResolver.CreateStyleCatalog(document);
            bool markup = WordOwnedParagraphs.IncludesDeletedRevisions;
            foreach (IEnumerable<OfficeXmlNode> story in stories ?? EnumerateListStories(document)) {
                // A numbering instance selects formatting and optional restarts. Instances
                // sharing an abstract definition otherwise advance one story-local sequence.
                var states = new Dictionary<(bool IsDefinition, int Id), ListCounterState>();
                var formerStates = new Dictionary<(bool IsDefinition, int Id), ListCounterState>();
                foreach (OfficeXmlNode node in story) {
                    cancellationToken.ThrowIfCancellationRequested();
                    bool listed = WordListNumberingResolver.TryResolve(node, document,
                        out WordListNumberingResolver.ResolvedNumbering numbering, catalog, cancellationToken);
                    OfficeXmlNode properties = markup || listed ? node.Child(WordXml.W, "pPr") : default;
                    OfficeXmlNode mark = properties.Child(WordXml.W, "rPr");
                    bool wasListed = listed;
                    WordListNumberingResolver.ResolvedNumbering former = numbering;
                    if (markup && properties.Child(WordXml.W, "pPrChange").Exists)
                        wasListed = WordListNumberingResolver.TryResolveBeforeRevision(node, document, catalog, out former, cancellationToken);
                    if (!listed && !wasListed) continue;
                    bool removed = mark.Child(WordXml.W, "moveFrom").Exists || markup && mark.Child(WordXml.W, "del").Exists;
                    bool counts = listed && !removed;
                    bool counted = markup && wasListed && !mark.Child(WordXml.W, "ins").Exists && !mark.Child(WordXml.W, "moveTo").Exists;
                    if (!listed && !counted) continue;
                    // Most paragraphs are not in a list, so only list paragraphs get a paragraph object.
                    WordParagraph paragraph = WordParagraph.Wrap(document, node);
                    ListItemCount? item = counts ? Count(paragraph, numbering, states, advance: true) : null;
                    ListItemCount? original = counted ? Count(paragraph, former, formerStates, advance: true) : null;
                    // A paragraph that is in neither count, such as one that was moved away in the final view, still shows a number.
                    ListItemCount? shown = item ?? original ?? (listed ? Count(paragraph, numbering, states, advance: false) : null);
                    if (shown is not { } label) continue;
                    if (listed != wasListed)
                        label = label with { Info = label.Info.WithRevision(listed ? ListRevision.Added : ListRevision.Removed) };
                    visit(paragraph, label, item == null ? null : original);
                }
            }

            ListItemCount? Count(WordParagraph paragraph, WordListNumberingResolver.ResolvedNumbering numbering,
                Dictionary<(bool IsDefinition, int Id), ListCounterState> states, bool advance) {
                if (GetListInfo(paragraph, numbering, catalog.ListDefinitions) is not { } info) return null;
                int level = info.Level;
                if (level < 0 || level >= MaximumListNestingDepth)
                    throw new System.IO.InvalidDataException($"The Word list level {level} exceeds the {MaximumListNestingDepth}-level traversal limit.");
                catalog.ListDefinitions.TryGetValue(numbering.NumberId, out ListNumberingDefinition? definition);
                var key = definition?.AbstractNumberId is int id ? (true, id) : (false, numbering.NumberId);
                if (!states.TryGetValue(key, out ListCounterState? state)) states.Add(key, state = new ListCounterState());
                if (!advance) state = state.Copy();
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
                state.Indices[level] = next + 1;
                return new ListItemCount(info, (int)next, state);
            }
        }

        /// <summary>A list paragraph's number and the counters it was taken from, which hold until the next paragraph is numbered.</summary>
        private readonly record struct ListItemCount(ListInfo Info, int Index, ListCounterState State);

        private sealed class ListCounterState {
            internal Dictionary<int, long> Indices { get; private init; } = new();
            internal Dictionary<int, WordNumberFormat?> Formats { get; } = new();
            internal HashSet<(int NumberId, int Level)> SeenInstanceLevels { get; private init; } = new();

            internal ListCounterState Copy() => new() { Indices = new(Indices), SeenInstanceLevels = new(SeenInstanceLevels) };
        }
    }
}
