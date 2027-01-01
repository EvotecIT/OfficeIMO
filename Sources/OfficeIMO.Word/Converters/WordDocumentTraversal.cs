using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Provides helper methods for traversing documents and resolving list markers.
    /// </summary>
    internal static partial class WordDocumentTraversal {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private static readonly AsyncLocal<ListInfoSnapshot?> ActiveListInfoSnapshot = new();

        private sealed class ListInfoSnapshot {
            internal ListInfoSnapshot(WordDocument document,
                IReadOnlyDictionary<WordParagraph, ResolvedListMarker> markers,
                IReadOnlyDictionary<WordParagraph, (int Level, string Marker)>? renderMarkers = null) {
                Document = document;
                Markers = markers;
                RenderMarkers = renderMarkers;
            }
            internal WordDocument Document { get; }
            internal IReadOnlyDictionary<WordParagraph, ResolvedListMarker> Markers { get; }
            internal IReadOnlyDictionary<WordParagraph, (int Level, string Marker)>? RenderMarkers { get; }
        }

        /// <summary>The markers of a document with those of a few copied paragraphs, without copying the rest.</summary>
        private sealed class AliasedMarkers<T>(IReadOnlyDictionary<WordParagraph, T> source) : IReadOnlyDictionary<WordParagraph, T> {
            internal Dictionary<WordParagraph, T> Aliases { get; } = new(ParagraphReferenceComparer.Instance);
            public T this[WordParagraph key] => TryGetValue(key, out T? value) ? value! : throw new KeyNotFoundException();
            public IEnumerable<WordParagraph> Keys => this.Select(pair => pair.Key);
            public IEnumerable<T> Values => this.Select(pair => pair.Value);
            public int Count => this.Count<KeyValuePair<WordParagraph, T>>();
            public bool ContainsKey(WordParagraph key) => Aliases.ContainsKey(key) || source.ContainsKey(key);
            public bool TryGetValue(WordParagraph key, out T value) => Aliases.TryGetValue(key, out value!) || source.TryGetValue(key, out value!);
            public IEnumerator<KeyValuePair<WordParagraph, T>> GetEnumerator() => source.Where(pair => !Aliases.ContainsKey(pair.Key)).Concat(Aliases).GetEnumerator();
            System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
        }

        private sealed class ListInfoSnapshotScope : IDisposable {
            private readonly ListInfoSnapshot? _previous;
            internal ListInfoSnapshotScope(ListInfoSnapshot? previous) => _previous = previous;
            public void Dispose() => ActiveListInfoSnapshot.Value = _previous;
        }

        private static readonly AsyncLocal<ListNumberingCatalogScope?> ActiveListNumberingCatalog = new();

        private sealed class ListNumberingCatalogScope : IDisposable {
            private readonly ListNumberingCatalogScope? _previous;
            internal ListNumberingCatalogScope(WordDocument document, WordListNumberingResolver.StyleCatalog catalog,
                ListNumberingCatalogScope? previous) {
                Document = document;
                Catalog = catalog;
                _previous = previous;
            }
            internal WordDocument Document { get; }
            internal WordListNumberingResolver.StyleCatalog Catalog { get; }
            public void Dispose() => ActiveListNumberingCatalog.Value = _previous;
        }

        /// <summary>
        /// Reuses one style and numbering catalog for list resolution while a caller reads the
        /// document without changing its styles or numbering. Without this scope, every
        /// unsnapshotted <see cref="GetListInfo(WordParagraph)"/> call rebuilds both.
        /// </summary>
        internal static IDisposable UseListNumberingCatalog(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            ListNumberingCatalogScope? previous = ActiveListNumberingCatalog.Value;
            if (previous != null && ReferenceEquals(previous.Document, document))
                return new ListNumberingCatalogScope(document, previous.Catalog, previous);
            return UseListNumberingCatalog(document, CreateListNumberingCatalog(document));
        }

        /// <summary>
        /// Builds the catalog that <see cref="UseListNumberingCatalog(WordDocument, WordListNumberingResolver.StyleCatalog)"/>
        /// makes current, for callers such as iterators that can't keep a scope open between calls.
        /// </summary>
        internal static WordListNumberingResolver.StyleCatalog CreateListNumberingCatalog(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            return WordListNumberingResolver.CreateStyleCatalog(document);
        }

        /// <summary>Makes a catalog built earlier for <paramref name="document"/> current until the scope is disposed.</summary>
        internal static IDisposable UseListNumberingCatalog(WordDocument document, WordListNumberingResolver.StyleCatalog catalog) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(catalog);
            var scope = new ListNumberingCatalogScope(document, catalog, ActiveListNumberingCatalog.Value);
            ActiveListNumberingCatalog.Value = scope;
            return scope;
        }

        private static WordListNumberingResolver.StyleCatalog? GetActiveListNumberingCatalog(WordDocument document) {
            ListNumberingCatalogScope? scope = ActiveListNumberingCatalog.Value;
            return scope != null && ReferenceEquals(scope.Document, document) ? scope.Catalog : null;
        }

        /// <summary>Returns the list level whose indents a style keeps although the level numbers another style.</summary>
        internal static ListLevelDefinition? GetLevelOfStyleWithoutNumber(WordDocument document, string? styleId) {
            WordListNumberingResolver.StyleCatalog catalog = GetActiveListNumberingCatalog(document) ?? WordListNumberingResolver.GetCachedStyleCatalog(document);
            return styleId != null && catalog.StylesWithoutLevel.TryGetValue(styleId, out WordListNumberingResolver.ResolvedNumbering numbering) &&
                catalog.ListDefinitions.TryGetValue(numbering.NumberId, out ListNumberingDefinition? definition) &&
                definition.Levels.TryGetValue(numbering.Level, out ListLevelDefinition level) ? level : null;
        }

        internal static IDisposable UseResolvedListMarkers(WordDocument document,
            IReadOnlyDictionary<WordParagraph, ResolvedListMarker> markers,
            IReadOnlyDictionary<WordParagraph, (int Level, string Marker)>? renderMarkers = null) {
            ListInfoSnapshot? previous = ActiveListInfoSnapshot.Value;
            ActiveListInfoSnapshot.Value = new ListInfoSnapshot(document, markers, renderMarkers);
            return new ListInfoSnapshotScope(previous);
        }

        /// <summary>
        /// Lets detached copies of paragraphs, such as projected frame content, resolve the same
        /// list information and markers as the paragraphs they were copied from.
        /// </summary>
        internal static IDisposable UseListParagraphAliases(WordDocument document,
            IReadOnlyDictionary<OfficeXmlNode, OfficeXmlNode> copiesToSources) {
            ListInfoSnapshot? active = ActiveListInfoSnapshot.Value;
            if (active == null || !ReferenceEquals(active.Document, document) || copiesToSources.Count == 0)
                return new ListInfoSnapshotScope(active);
            var markers = new AliasedMarkers<ResolvedListMarker>(active.Markers);
            AliasedMarkers<(int Level, string Marker)>? renderMarkers = active.RenderMarkers == null ? null : new(active.RenderMarkers);
            foreach (var alias in copiesToSources) {
                if (!alias.Key.Is(W, "p") || !alias.Value.Is(W, "p")) continue;
                WordParagraph source = WordParagraph.Wrap(document, alias.Value);
                WordParagraph copy = WordParagraph.Wrap(document, alias.Key);
                if (active.Markers.TryGetValue(source, out ResolvedListMarker marker)) markers.Aliases[copy] = marker;
                if (active.RenderMarkers != null && active.RenderMarkers.TryGetValue(source, out var render)) renderMarkers!.Aliases[copy] = render;
            }
            ActiveListInfoSnapshot.Value = new ListInfoSnapshot(document, markers, renderMarkers);
            return new ListInfoSnapshotScope(active);
        }

        /// <summary>The label a list paragraph had before the tracked changes.</summary>
        internal sealed class FormerListMarker {
            internal FormerListMarker(ListInfo info, string marker) {
                Info = info;
                Marker = marker;
            }

            internal ListInfo Info { get; }
            internal string Marker { get; }
        }

        /// <summary>A tracked change of a paragraph's numbering.</summary>
        internal enum ListRevision { None, Added, Removed }

        /// <summary>
        /// Describes list information for a paragraph.
        /// </summary>
        public readonly struct ListInfo {
            /// <summary>Initializes a list descriptor using the original public constructor shape.</summary>
            public ListInfo(int level, bool ordered, int start, WordNumberFormat? format, string? text, int? leftIndentTwips, int? hangingIndentTwips)
                : this(level, ordered, markerVisible: true, start, format, text, leftIndentTwips, hangingIndentTwips, null, null, null, null, null, null, null, pictureBulletId: null) {
            }

            /// <summary>
            /// Initializes a new instance of the <see cref="ListInfo"/> struct.
            /// </summary>
            /// <param name="level">Zero-based numbering level.</param>
            /// <param name="ordered"><c>true</c> if the list uses numbering; otherwise, <c>false</c>.</param>
            /// <param name="start">Starting index for the list.</param>
            /// <param name="format">Numbering format for the list.</param>
            /// <param name="text">Raw text pattern defining the marker.</param>
            /// <param name="leftIndentTwips">List text position in twentieths of a point, when defined.</param>
            /// <param name="hangingIndentTwips">List marker hanging indentation in twentieths of a point, when defined.</param>
            /// <param name="markerFontFamily">Marker font family from the numbering level, when defined.</param>
            /// <param name="markerBold">Marker bold setting from the numbering level, when defined.</param>
            /// <param name="markerItalic">Marker italic setting from the numbering level, when defined.</param>
            /// <param name="markerColorHex">Marker color from the numbering level, when defined.</param>
            /// <param name="levelJustification">Marker justification from the numbering level, when defined.</param>
            /// <param name="levelSuffix">Marker suffix from the numbering level, when defined.</param>
            public ListInfo(int level, bool ordered, int start, WordNumberFormat? format, string? text, int? leftIndentTwips = null, int? hangingIndentTwips = null, string? markerFontFamily = null, bool? markerBold = null, bool? markerItalic = null, string? markerColorHex = null, OfficeHorizontalAlignment? levelJustification = null, WordListLevelSuffix? levelSuffix = null)
                : this(level, ordered, markerVisible: true, start, format, text, leftIndentTwips, hangingIndentTwips, markerFontFamily, markerBold, markerItalic, markerColorHex, markerFontSize: null, levelJustification, levelSuffix, pictureBulletId: null) {
            }

            internal ListInfo(int level, bool ordered, bool markerVisible, int start, WordNumberFormat? format, string? text, int? leftIndentTwips, int? hangingIndentTwips, string? markerFontFamily, bool? markerBold, bool? markerItalic, string? markerColorHex, double? markerFontSize, OfficeHorizontalAlignment? levelJustification, WordListLevelSuffix? levelSuffix, int? pictureBulletId, long? markerCharacterScale = null, int? markerCharacterSpacingTwips = null, OfficeXmlNode levelTabStops = default, bool legalNumbering = false, int? firstLineIndentTwips = null, (int Space, int Indent)? legacySpacing = null, ListRevision revision = ListRevision.None) {
                Level = level;
                Ordered = ordered;
                MarkerVisible = markerVisible;
                Start = start;
                NumberFormat = format;
                LevelText = text;
                LeftIndentTwips = leftIndentTwips;
                HangingIndentTwips = hangingIndentTwips;
                MarkerFontFamily = markerFontFamily;
                MarkerBold = markerBold;
                MarkerItalic = markerItalic;
                MarkerColorHex = markerColorHex;
                MarkerFontSize = markerFontSize;
                MarkerCharacterScale = markerCharacterScale;
                MarkerCharacterSpacingTwips = markerCharacterSpacingTwips;
                Alignment = levelJustification;
                LevelSuffix = levelSuffix;
                PictureBulletId = pictureBulletId;
                LevelTabStops = levelTabStops;
                LegalNumbering = legalNumbering;
                FirstLineIndentTwips = firstLineIndentTwips;
                LegacySpacing = legacySpacing;
                Revision = revision;
            }

            /// <summary>
            /// The label of a paragraph a tracked change put into or took out of its list. A markup view still shows a
            /// removed number, but the paragraph has its new indents and the number reaches for its own tab stops.
            /// </summary>
            internal ListInfo WithRevision(ListRevision revision) {
                bool removed = revision == ListRevision.Removed;
                return new ListInfo(Level, Ordered, MarkerVisible, Start, NumberFormat, LevelText, removed ? null : LeftIndentTwips,
                    removed ? null : HangingIndentTwips, MarkerFontFamily, MarkerBold, MarkerItalic, MarkerColorHex, MarkerFontSize,
                    Alignment, LevelSuffix, PictureBulletId, MarkerCharacterScale, MarkerCharacterSpacingTwips,
                    removed ? default : LevelTabStops, LegalNumbering, removed ? null : FirstLineIndentTwips, LegacySpacing, revision) {
                    ParagraphJustification = removed ? null : ParagraphJustification, MarkerUnderline = MarkerUnderline, MarkerStrike = MarkerStrike,
                    MarkerCaps = MarkerCaps, MarkerSmallCaps = MarkerSmallCaps
                };
            }

            internal ListInfo WithFormer(FormerListMarker former) => this with { Former = former };

            /// <summary>The different label the paragraph had before the tracked changes, which a markup view shows struck before this one.</summary>
            internal FormerListMarker? Former { get; init; }
            /// <summary>The tracked change of the paragraph's numbering a markup view shows on this label.</summary>
            internal ListRevision Revision { get; }
            internal bool LegalNumbering { get; }
            internal OfficeXmlNode LevelTabStops { get; }
            /// <summary>First line offset of a level that does not hang its marker, in twentieths of a point, when defined.</summary>
            internal int? FirstLineIndentTwips { get; }
            /// <summary>Space after the marker and least marker width of a level in Word 95's numbering, which uses no tab.</summary>
            internal (int Space, int Indent)? LegacySpacing { get; }

            internal OfficeXmlNode LevelTabStopsNode() => LevelTabStops;

            /// <summary>Justification that the numbering level gives its paragraphs, when defined.</summary>
            internal string? ParagraphJustification { get; init; }

            /// <summary>Marker underline from the numbering level as the file spells it, when defined.</summary>
            internal string? MarkerUnderline { get; init; }
            internal bool? MarkerStrike { get; init; }
            internal bool? MarkerCaps { get; init; }
            internal bool? MarkerSmallCaps { get; init; }

            /// <summary>Zero-based nesting level.</summary>
            public int Level { get; }
            /// <summary>Indicates whether numbering is used.</summary>
            public bool Ordered { get; }
            /// <summary>Indicates whether the effective numbering level displays a marker.</summary>
            public bool MarkerVisible { get; }
            /// <summary>Starting index for the list.</summary>
            public int Start { get; }
            /// <summary>Numbering format applied to the list.</summary>
            public WordNumberFormat? NumberFormat { get; }
            /// <summary>Pattern used to build the list marker.</summary>
            public string? LevelText { get; }
            /// <summary>List text position in twentieths of a point, when defined.</summary>
            public int? LeftIndentTwips { get; }
            /// <summary>List marker hanging indentation in twentieths of a point, when defined.</summary>
            public int? HangingIndentTwips { get; }
            /// <summary>Marker font family from the numbering level, when defined.</summary>
            public string? MarkerFontFamily { get; }
            /// <summary>Marker bold setting from the numbering level, when defined.</summary>
            public bool? MarkerBold { get; }
            /// <summary>Marker italic setting from the numbering level, when defined.</summary>
            public bool? MarkerItalic { get; }
            /// <summary>Marker color from the numbering level, when defined.</summary>
            public string? MarkerColorHex { get; }
            /// <summary>Marker font size from the numbering level, in points, when defined.</summary>
            public double? MarkerFontSize { get; }
            /// <summary>Marker character width from the effective numbering level, as a percentage, when defined.</summary>
            public long? MarkerCharacterScale { get; }
            /// <summary>Marker character spacing from the effective numbering level, in twentieths of a point, when defined.</summary>
            public int? MarkerCharacterSpacingTwips { get; }
            /// <summary>Marker justification from the numbering level, when defined.</summary>
            public OfficeHorizontalAlignment? Alignment { get; }
            /// <summary>Marker suffix from the numbering level, when defined.</summary>
            public WordListLevelSuffix? LevelSuffix { get; }
            /// <summary>Picture-bullet identifier from the effective numbering level, when defined.</summary>
            public int? PictureBulletId { get; }
        }

        /// <summary>
        /// Describes a list marker after Word numbering semantics and legacy symbol-font
        /// characters have been projected to portable Unicode text.
        /// </summary>
        internal readonly struct ResolvedListMarker {
            internal ResolvedListMarker(ListInfo info, int index, string marker, bool useTextFont) {
                Info = info;
                Level = info.Level;
                Index = index;
                Marker = marker;
                UseTextFont = useTextFont;
                PictureBulletId = info.PictureBulletId;
            }

            internal ListInfo Info { get; }
            internal int Level { get; }
            internal int Index { get; }
            internal string Marker { get; }
            internal bool UseTextFont { get; }
            internal int? PictureBulletId { get; }
        }

        /// <summary>
        /// Enumerates all sections within the document.
        /// </summary>
        public static IEnumerable<WordSection> EnumerateSections(WordDocument document) {
            return document?.Sections ?? Enumerable.Empty<WordSection>();
        }

        /// <summary>
        /// Resolves list information for the given paragraph.
        /// </summary>
        /// <param name="paragraph">Paragraph to inspect.</param>
        /// <returns>List info for the paragraph or null when paragraph isn't a list item.</returns>
        public static ListInfo? GetListInfo(WordParagraph paragraph) {
            if (paragraph == null || paragraph._document == null || paragraph.ParagraphNode.IsNone) return null;
            ListInfoSnapshot? snapshot = ActiveListInfoSnapshot.Value;
            if (snapshot != null && ReferenceEquals(snapshot.Document, paragraph._document))
                return snapshot.Markers.TryGetValue(paragraph, out ResolvedListMarker marker) ? marker.Info : null;
            WordListNumberingResolver.StyleCatalog? activeCatalog = GetActiveListNumberingCatalog(paragraph._document);
            if (activeCatalog != null) return GetListInfo(paragraph, activeCatalog.ListDefinitions, activeCatalog);
            if (!WordListNumberingResolver.TryResolve(paragraph, out WordListNumberingResolver.ResolvedNumbering numbering)) {
                return null;
            }

            var definitions = WordListNumberingResolver.GetCachedStyleCatalog(paragraph._document).ListDefinitions;
            return GetListInfo(paragraph, numbering, definitions);
        }

        private static ListInfo? GetListInfo(WordParagraph paragraph, IReadOnlyDictionary<int, ListNumberingDefinition> definitions, WordListNumberingResolver.StyleCatalog styleCatalog) {
            if (paragraph == null ||
                !WordListNumberingResolver.TryResolve(paragraph, out WordListNumberingResolver.ResolvedNumbering numbering, styleCatalog)) {
                return null;
            }

            return GetListInfo(paragraph, numbering, definitions);
        }

        private static ListInfo? GetListInfo(
            WordParagraph paragraph,
            WordListNumberingResolver.ResolvedNumbering numbering,
            IReadOnlyDictionary<int, ListNumberingDefinition> definitions) {
            int level = numbering.Level;
            int? overrideStart = null;
            int start = 1;
            WordNumberFormat? numberFormat = null;
            string? levelText = null;
            int? leftIndentTwips = null;
            int? hangingIndentTwips = null;
            string? markerFontFamily = null;
            bool? markerBold = null;
            bool? markerItalic = null;
            string? markerColorHex = null;
            double? markerFontSize = null;
            long? markerCharacterScale = null;
            int? markerCharacterSpacingTwips = null;
            OfficeHorizontalAlignment? levelJustification = null;
            WordListLevelSuffix? levelSuffix = null;
            int? pictureBulletId = null;
            OfficeXmlNode levelTabStops = default;
            bool legalNumbering = false;
            int? firstLineIndentTwips = null;
            (int Space, int Indent)? legacySpacing = null;
            string? paragraphJustification = null;
            string? markerUnderline = null;
            bool? markerStrike = null, markerCaps = null, markerSmallCaps = null;

            ListNumberingDefinition? definition = null;
            definitions.TryGetValue(numbering.NumberId, out definition);
            if (definition != null &&
                definition.StartOverrides.TryGetValue(level, out int overrideValue)) {
                overrideStart = overrideValue;
                start = overrideValue;
            }

            if (definition != null && definition.Levels.TryGetValue(level, out ListLevelDefinition levelDefinition)) {
                if (!overrideStart.HasValue) {
                    start = levelDefinition.Start;
                }
                legalNumbering = levelDefinition.LegalNumbering;
                numberFormat = levelDefinition.NumberFormat;
                levelText = levelDefinition.LevelText;
                leftIndentTwips = levelDefinition.LeftIndentTwips;
                hangingIndentTwips = levelDefinition.HangingIndentTwips;
                markerFontFamily = ResolveThemeFont(paragraph._document, levelDefinition.MarkerThemeFont) ?? levelDefinition.MarkerFontFamily;
                markerBold = levelDefinition.MarkerBold;
                markerItalic = levelDefinition.MarkerItalic;
                markerColorHex = levelDefinition.MarkerColorHex;
                markerFontSize = levelDefinition.MarkerFontSize;
                markerCharacterScale = levelDefinition.MarkerCharacterScale;
                markerCharacterSpacingTwips = levelDefinition.MarkerCharacterSpacingTwips;
                levelJustification = levelDefinition.Alignment;
                levelSuffix = levelDefinition.LevelSuffix;
                pictureBulletId = levelDefinition.PictureBulletId;
                levelTabStops = levelDefinition.LevelTabStops;
                firstLineIndentTwips = levelDefinition.FirstLineIndentTwips;
                legacySpacing = levelDefinition.LegacySpacing;
                paragraphJustification = levelDefinition.ParagraphJustification;
                markerUnderline = levelDefinition.MarkerUnderline;
                markerStrike = levelDefinition.MarkerStrike;
                markerCaps = levelDefinition.MarkerCaps;
                markerSmallCaps = levelDefinition.MarkerSmallCaps;
            }

            if (levelText?.Length > MaximumListMarkerLength) throw ListMarkerLengthExceeded();
            bool markerVisible = pictureBulletId.HasValue || numberFormat == WordNumberFormat.Bullet ||
                !ReferencesDeeperLevel(levelText, level) && (numberFormat != WordNumberFormat.None || HasLiteralLabel(levelText, level));
            bool ordered = pictureBulletId.HasValue ? false : numberFormat.HasValue
                ? numberFormat.Value != WordNumberFormat.Bullet && numberFormat.Value != WordNumberFormat.None
                : definition?.Style switch {
                    WordListStyle.Bulleted => false,
                    WordListStyle.BulletedChars => false,
                    _ => true,
                };
            return new ListInfo(level, ordered, markerVisible, start, numberFormat, levelText, leftIndentTwips, hangingIndentTwips, markerFontFamily, markerBold, markerItalic, markerColorHex, markerFontSize, levelJustification, levelSuffix, pictureBulletId, markerCharacterScale, markerCharacterSpacingTwips, levelTabStops, legalNumbering, firstLineIndentTwips, legacySpacing) {
                ParagraphJustification = paragraphJustification, MarkerUnderline = markerUnderline, MarkerStrike = markerStrike,
                MarkerCaps = markerCaps, MarkerSmallCaps = markerSmallCaps
            };
        }

        /// <summary>
        /// Builds a lookup of list markers for all paragraphs in the document.
        /// </summary>
        public static Dictionary<WordParagraph, (int Level, string Marker)> BuildListMarkers(WordDocument document) {
            Dictionary<WordParagraph, ResolvedListMarker> resolved = BuildResolvedListMarkers(document);
            var result = new Dictionary<WordParagraph, (int, string)>(ParagraphReferenceComparer.Instance);
            foreach (KeyValuePair<WordParagraph, ResolvedListMarker> item in resolved) {
                result[item.Key] = (item.Value.Level, item.Value.Marker);
            }

            return result;
        }

        internal sealed class ListMarkerRenderScope : IDisposable {
            private readonly IDisposable _listInfoScope;
            internal ListMarkerRenderScope(IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> markers,
                IDisposable listInfoScope) {
                Markers = markers;
                _listInfoScope = listInfoScope;
            }
            internal IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> Markers { get; }
            public void Dispose() => _listInfoScope.Dispose();
        }

        internal static ListMarkerRenderScope BuildListMarkersForRendering(
            WordDocument document, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            ListInfoSnapshot? active = ActiveListInfoSnapshot.Value;
            if (ReferenceEquals(active?.Document, document) && active.RenderMarkers != null)
                return new ListMarkerRenderScope(active.RenderMarkers, new ListInfoSnapshotScope(active));
            Dictionary<WordParagraph, ResolvedListMarker> resolved = BuildResolvedListMarkers(document, cancellationToken);
            var result = new Dictionary<WordParagraph, (int, string)>(ParagraphReferenceComparer.Instance);
            foreach (KeyValuePair<WordParagraph, ResolvedListMarker> item in resolved)
                result[item.Key] = (item.Value.Level, item.Value.Marker);
            return new ListMarkerRenderScope(result, UseResolvedListMarkers(document, resolved, result));
        }

        internal static string ResolveTextListMarkerSuffix(WordListLevelSuffix? suffix) => suffix switch {
            WordListLevelSuffix.Nothing => string.Empty,
            WordListLevelSuffix.Space => " ",
            _ => "\t"
        };

        internal static bool ShouldUseTextFontForMarker(ListInfo? info, string marker) {
            if (info == null) return false;
            if (info.Value.PictureBulletId.HasValue) return true;
            (string normalized, bool useTextFont) = OfficeIMO.Drawing.OfficeTextListMarkerNormalizer.Normalize(info.Value.LevelText ?? string.Empty, info.Value.MarkerFontFamily);
            return useTextFont && string.Equals(normalized, marker, StringComparison.Ordinal);
        }

        internal static Dictionary<int, ListNumberingDefinition> BuildListNumberingDefinitions(OfficeXmlNode numbering,
            Dictionary<int, OfficeXmlNode> abstracts) {
            var result = new Dictionary<int, ListNumberingDefinition>();
            var levelTabSnapshots = new Dictionary<OfficeXmlNode, OfficeXmlNode>();

            foreach (OfficeXmlNode instance in numbering.Children(W, "num")) {
                if (instance.WInt32("numId") is not int numberId) continue;
                OfficeXmlNode abstractNum = default;
                if (instance.Child(W, "abstractNumId").WInt32("val") is int abstractId)
                    abstracts.TryGetValue(abstractId, out abstractNum);
                abstractNum = FollowNumberingStyleLink(abstractNum, abstracts.Values);

                var startOverrides = new Dictionary<int, int>();
                var levelOverrides = new Dictionary<int, OfficeXmlNode>();
                foreach (OfficeXmlNode levelOverride in instance.Children(W, "lvlOverride")) {
                    if (levelOverride.WInt32("ilvl") is not int index) continue;
                    if (levelOverride.Child(W, "startOverride").WInt32("val") is int start && !startOverrides.ContainsKey(index))
                        startOverrides.Add(index, start);
                    OfficeXmlNode replacement = levelOverride.Child(W, "lvl");
                    if (!replacement.IsNone && !levelOverrides.ContainsKey(index)) levelOverrides.Add(index, replacement);
                }

                var levels = new Dictionary<int, ListLevelDefinition>();
                foreach (OfficeXmlNode level in abstractNum.Children(W, "lvl")) {
                    if (level.WInt32("ilvl") is not int index || levels.ContainsKey(index)) continue;
                    OfficeXmlNode effectiveLevel = levelOverrides.TryGetValue(index, out OfficeXmlNode replacement)
                        ? replacement : level;
                    levels.Add(index, CreateLevelDefinition(index, effectiveLevel, levelTabSnapshots,
                        level.Child(W, "start").WInt32("val") ?? 1, level.Child(W, "lvlRestart").WInt32("val")));
                }
                foreach (KeyValuePair<int, OfficeXmlNode> replacement in levelOverrides) {
                    if (!levels.ContainsKey(replacement.Key))
                        levels.Add(replacement.Key, CreateLevelDefinition(replacement.Key, replacement.Value, levelTabSnapshots));
                }

                result[numberId] = new ListNumberingDefinition(numberId, abstractNum.WInt32("abstractNumId"),
                    WordListStyles.MatchStyle(abstractNum.Child(W, "tmpl").WVal()), startOverrides, levels);
            }
            return result;
        }

        /// <summary>A definition that only names a numbering style takes its levels from the definition that style is linked to.</summary>
        internal static OfficeXmlNode FollowNumberingStyleLink(OfficeXmlNode definition, IEnumerable<OfficeXmlNode> definitions) {
            string? link = definition.Child(W, "numStyleLink").WVal();
            if (string.IsNullOrEmpty(link) || !definition.Child(W, "lvl").IsNone) return definition;
            foreach (OfficeXmlNode candidate in definitions) {
                if (string.Equals(candidate.Child(W, "styleLink").WVal(), link, StringComparison.Ordinal)) return candidate;
            }
            return definition;
        }

        private static ListLevelDefinition CreateLevelDefinition(int level, OfficeXmlNode effectiveLevel,
            Dictionary<OfficeXmlNode, OfficeXmlNode> levelTabSnapshots, int? abstractStart = null, int? restartLevel = null) {
            // A full level override changes formatting, but the separate start override controls where counting begins.
            OfficeXmlNode paragraphProperties = effectiveLevel.Child(W, "pPr");
            OfficeXmlNode indentation = paragraphProperties.Child(W, "ind");
            OfficeXmlNode markerProperties = effectiveLevel.Child(W, "rPr");
            if (!levelTabSnapshots.TryGetValue(effectiveLevel, out OfficeXmlNode levelTabStops)) {
                levelTabStops = CloneListLevelTabStops(paragraphProperties.Child(W, "tabs"));
                levelTabSnapshots.Add(effectiveLevel, levelTabStops);
            }
            WordNumberFormat? format = WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(
                effectiveLevel.ChildVal("numFmt") ?? string.Empty, out WordNumberFormat parsedFormat) ? parsedFormat : null;
            WordListLevelSuffix? suffix = WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(
                effectiveLevel.ChildVal("suff") ?? string.Empty, out WordListLevelSuffix parsedSuffix) ? parsedSuffix : null;

            OfficeXmlNode legacy = effectiveLevel.Child(W, "legacy");
            OfficeXmlNode fonts = markerProperties.Child(W, "rFonts");
            // Bullets and other signs take the high-ANSI font, numbers and letters the ASCII one. A theme font counts only for its own kind of text.
            string? labelText = effectiveLevel.Child(W, "lvlText").WVal();
            string fontSlot = labelText is { Length: > 0 } && labelText[0] > 0x7F &&
                FirstNonWhiteSpace(fonts.WAttr("hAnsiTheme"), fonts.WAttr("hAnsi")) != null ? "hAnsi" : "ascii";
            return new ListLevelDefinition(
                level: level,
                start: abstractStart ?? effectiveLevel.Child(W, "start").WInt32("val") ?? 1,
                numberFormat: format,
                levelText: labelText,
                leftIndentTwips: indentation.WInt32("left") ?? indentation.WInt32("start"),
                hangingIndentTwips: indentation.WInt32("hanging"),
                sourceIndentation: indentation,
                markerFontFamily: FirstNonWhiteSpace(fonts.WAttr(fontSlot)),
                markerBold: markerProperties.Child(W, "b").OnOff(),
                markerItalic: markerProperties.Child(W, "i").OnOff(),
                markerColorHex: markerProperties.Child(W, "color").WVal(),
                markerFontSize: ResolveListMarkerFontSize(markerProperties.Child(W, "sz").WVal()),
                markerCharacterScale: OfficeXmlViewValues.ParseInt64(markerProperties.Child(W, "w").WVal()),
                markerCharacterSpacingTwips: markerProperties.Child(W, "spacing").WInt32("val"),
                levelJustification: WordListLevel.ReadLevelJustification(effectiveLevel.Child(W, "lvlJc").WVal()),
                levelSuffix: suffix,
                pictureBulletId: effectiveLevel.Child(W, "lvlPicBulletId").WInt32("val"),
                restartLevel: restartLevel,
                levelTabStops: levelTabStops,
                legalNumbering: effectiveLevel.Child(W, "isLgl").OnOff() == true,
                firstLineIndentTwips: indentation.WInt32("firstLine"),
                legacySpacing: OfficeXmlViewValues.ParseOnOff(legacy.WAttr("legacy")) == true
                    ? (legacy.WInt32("legacySpace") ?? 0, legacy.WInt32("legacyIndent") ?? 0) : null) {
                ParagraphJustification = paragraphProperties.Child(W, "jc").WVal(),
                MarkerThemeFont = FirstNonWhiteSpace(fonts.WAttr(fontSlot + "Theme")),
                MarkerUnderline = markerProperties.Child(W, "u").WVal(),
                MarkerStrike = markerProperties.Child(W, "strike").OnOff(),
                MarkerCaps = markerProperties.Child(W, "caps").OnOff(),
                MarkerSmallCaps = markerProperties.Child(W, "smallCaps").OnOff()
            };
        }

        private static IEnumerable<IEnumerable<OfficeXmlNode>> EnumerateListStories(WordDocument document) {
            // Sections can share a header or footer, whose paragraphs are counted once.
            var seen = new HashSet<OfficeXmlNode>();

            IEnumerable<OfficeXmlNode> EnumerateStory(OfficeXmlNode root) {
                if (!seen.Add(root)) yield break;
                foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(root)) {
                    if (WordParagraph.IsStoryParagraph(node)) yield return node;
                }
            }

            WordPartView? main = WordPackageView.For(document).Main;
            yield return EnumerateStory(main?.RootNamed(W, "document").Child(W, "body") ?? default);
            foreach (WordSection section in document.Sections) {
                foreach (WordHeaderFooter? headerFooter in new WordHeaderFooter?[] {
                    section.Headers.Default, section.Headers.First, section.Headers.Even,
                    section.Footers.Default, section.Footers.First, section.Footers.Even }) {
                    if (headerFooter == null) continue;
                    OfficeXmlNode root = headerFooter.StoryRoot;
                    if (root.Tree is { } tree) headerFooter.TrackOwnedParagraphs(tree);
                    yield return EnumerateStory(root);
                }
            }
        }

        internal sealed class ListNumberingDefinition {
            internal ListNumberingDefinition(
                int numberId,
                int? abstractNumberId,
                WordListStyle style,
                IReadOnlyDictionary<int, int> startOverrides,
                IReadOnlyDictionary<int, ListLevelDefinition> levels) {
                NumberId = numberId;
                AbstractNumberId = abstractNumberId;
                Style = style;
                StartOverrides = startOverrides;
                Levels = levels;
            }

            internal int NumberId { get; }
            internal int? AbstractNumberId { get; }
            internal WordListStyle Style { get; }
            internal IReadOnlyDictionary<int, int> StartOverrides { get; }
            internal IReadOnlyDictionary<int, ListLevelDefinition> Levels { get; }
        }

        internal readonly struct ListLevelDefinition {
            internal ListLevelDefinition(
                int level,
                int start,
                WordNumberFormat? numberFormat,
                string? levelText,
                int? leftIndentTwips,
                int? hangingIndentTwips,
                OfficeXmlNode sourceIndentation,
                string? markerFontFamily,
                bool? markerBold,
                bool? markerItalic,
                string? markerColorHex,
                double? markerFontSize,
                long? markerCharacterScale,
                int? markerCharacterSpacingTwips,
                OfficeHorizontalAlignment? levelJustification,
                WordListLevelSuffix? levelSuffix,
                int? pictureBulletId,
                int? restartLevel,
                OfficeXmlNode levelTabStops,
                bool legalNumbering,
                int? firstLineIndentTwips,
                (int Space, int Indent)? legacySpacing) {
                Level = level;
                Start = start;
                NumberFormat = numberFormat;
                LevelText = levelText;
                LeftIndentTwips = leftIndentTwips;
                HangingIndentTwips = hangingIndentTwips;
                SourceIndentation = sourceIndentation;
                MarkerFontFamily = markerFontFamily;
                MarkerBold = markerBold;
                MarkerItalic = markerItalic;
                MarkerColorHex = markerColorHex;
                MarkerFontSize = markerFontSize;
                MarkerCharacterScale = markerCharacterScale;
                MarkerCharacterSpacingTwips = markerCharacterSpacingTwips;
                Alignment = levelJustification;
                LevelSuffix = levelSuffix;
                PictureBulletId = pictureBulletId;
                RestartLevel = restartLevel;
                LevelTabStops = levelTabStops;
                LegalNumbering = legalNumbering;
                FirstLineIndentTwips = firstLineIndentTwips;
                LegacySpacing = legacySpacing;
            }

            internal int Level { get; }
            internal int Start { get; }
            internal WordNumberFormat? NumberFormat { get; }
            internal string? LevelText { get; }
            internal int? LeftIndentTwips { get; }
            internal int? HangingIndentTwips { get; }
            internal OfficeXmlNode SourceIndentation { get; }
            internal string? MarkerFontFamily { get; }
            internal bool? MarkerBold { get; }
            internal bool? MarkerItalic { get; }
            internal string? MarkerColorHex { get; }
            internal double? MarkerFontSize { get; }
            internal long? MarkerCharacterScale { get; }
            internal int? MarkerCharacterSpacingTwips { get; }
            internal OfficeHorizontalAlignment? Alignment { get; }
            internal WordListLevelSuffix? LevelSuffix { get; }
            internal int? PictureBulletId { get; }
            // Word uses the abstract level's restart rule and ignores it in a full override.
            internal int? RestartLevel { get; }
            internal bool LegalNumbering { get; }
            internal OfficeXmlNode LevelTabStops { get; }
            internal int? FirstLineIndentTwips { get; }
            internal (int Space, int Indent)? LegacySpacing { get; }
            internal string? ParagraphJustification { get; init; }
            /// <summary>The theme font of the label, which goes before its named font.</summary>
            internal string? MarkerThemeFont { get; init; }
            internal string? MarkerUnderline { get; init; }
            internal bool? MarkerStrike { get; init; }
            internal bool? MarkerCaps { get; init; }
            internal bool? MarkerSmallCaps { get; init; }
        }

        private static string? ResolveThemeFont(WordDocument document, string? theme) {
            if (theme == null) return null;
            string? face = theme.StartsWith("major", StringComparison.Ordinal) ? "majorFont" : theme.StartsWith("minor", StringComparison.Ordinal) ? "minorFont" : null;
            string script = theme.EndsWith("Bidi", StringComparison.Ordinal) ? "cs" : theme.EndsWith("EastAsia", StringComparison.Ordinal) ? "ea" : "latin";
            return face == null ? null : FirstNonWhiteSpace(document.ThemeNode().Child(A, "themeElements").Child(A, "fontScheme").Child(A, face).Child(A, script).Attr("typeface"));
        }

        private static double? ResolveListMarkerFontSize(string? value) {
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double halfPoints) ||
                halfPoints <= 0D ||
                double.IsNaN(halfPoints) ||
                double.IsInfinity(halfPoints)) {
                return null;
            }

            return halfPoints / 2D;
        }

        private static string? FirstNonWhiteSpace(params string?[] values) {
            foreach (string? value in values) {
                if (!string.IsNullOrWhiteSpace(value)) {
                    return value;
                }
            }

            return null;
        }

        private sealed class ParagraphReferenceComparer : IEqualityComparer<WordParagraph> {
            public static readonly ParagraphReferenceComparer Instance = new();
            public bool Equals(WordParagraph? x, WordParagraph? y) => x?.ParagraphNode == y?.ParagraphNode;
            public int GetHashCode(WordParagraph obj) => obj.ParagraphNode.GetHashCode();
        }

    }
}
