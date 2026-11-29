using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Provides helper methods for traversing documents and resolving list markers.
    /// </summary>
    internal static partial class WordDocumentTraversal {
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
            var markers = new Dictionary<WordParagraph, ResolvedListMarker>(ParagraphReferenceComparer.Instance);
            foreach (var pair in active.Markers) markers[pair.Key] = pair.Value;
            Dictionary<WordParagraph, (int Level, string Marker)>? renderMarkers = null;
            if (active.RenderMarkers != null) {
                renderMarkers = new Dictionary<WordParagraph, (int Level, string Marker)>(ParagraphReferenceComparer.Instance);
                foreach (var pair in active.RenderMarkers) renderMarkers[pair.Key] = pair.Value;
            }
            foreach (var alias in copiesToSources) {
                if (!alias.Key.Is(W, "p") || !alias.Value.Is(W, "p")) continue;
                WordParagraph source = CreateListParagraph(document, alias.Value);
                WordParagraph copy = CreateListParagraph(document, alias.Key);
                if (active.Markers.TryGetValue(source, out ResolvedListMarker marker)) markers[copy] = marker;
                if (active.RenderMarkers != null && active.RenderMarkers.TryGetValue(source, out var render)) renderMarkers![copy] = render;
            }
            ActiveListInfoSnapshot.Value = new ListInfoSnapshot(document, markers, renderMarkers);
            return new ListInfoSnapshotScope(active);
        }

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
            public ListInfo(int level, bool ordered, int start, WordNumberFormat? format, string? text, int? leftIndentTwips = null, int? hangingIndentTwips = null, string? markerFontFamily = null, bool? markerBold = null, bool? markerItalic = null, string? markerColorHex = null, WordListLevelAlignment? levelJustification = null, WordListLevelSuffix? levelSuffix = null)
                : this(level, ordered, markerVisible: true, start, format, text, leftIndentTwips, hangingIndentTwips, markerFontFamily, markerBold, markerItalic, markerColorHex, markerFontSize: null, levelJustification, levelSuffix, pictureBulletId: null) {
            }

            internal ListInfo(int level, bool ordered, bool markerVisible, int start, WordNumberFormat? format, string? text, int? leftIndentTwips, int? hangingIndentTwips, string? markerFontFamily, bool? markerBold, bool? markerItalic, string? markerColorHex, double? markerFontSize, WordListLevelAlignment? levelJustification, WordListLevelSuffix? levelSuffix, int? pictureBulletId, long? markerCharacterScale = null, int? markerCharacterSpacingTwips = null, OfficeXmlNode levelTabStops = default, bool legalNumbering = false) {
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
                LevelJustification = levelJustification;
                LevelSuffix = levelSuffix;
                PictureBulletId = pictureBulletId;
                LevelTabStops = levelTabStops;
                LegalNumbering = legalNumbering;
            }

            internal bool LegalNumbering { get; }
            internal OfficeXmlNode LevelTabStops { get; }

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
            public WordListLevelAlignment? LevelJustification { get; }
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
            OfficeXmlNode direct = paragraph.ParagraphNode.WChild("pPr").WChild("numPr");
            WordListNumberingResolver.StyleCatalog? styleCatalog = ReadChildInteger(direct, "numId") > 0 &&
                ReadChildInteger(direct, "ilvl").HasValue
                ? null
                : WordListNumberingResolver.CreateStyleCatalog(paragraph._document);
            if (!WordListNumberingResolver.TryResolve(paragraph, out WordListNumberingResolver.ResolvedNumbering numbering, styleCatalog)) {
                return null;
            }

            Dictionary<int, ListNumberingDefinition> definitions = BuildListNumberingDefinitions(ReadNumberingRoot(paragraph._document));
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
            WordListLevelAlignment? levelJustification = null;
            WordListLevelSuffix? levelSuffix = null;
            int? pictureBulletId = null;
            OfficeXmlNode levelTabStops = default;
            bool legalNumbering = false;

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
                markerFontFamily = levelDefinition.MarkerFontFamily;
                markerBold = levelDefinition.MarkerBold;
                markerItalic = levelDefinition.MarkerItalic;
                markerColorHex = levelDefinition.MarkerColorHex;
                markerFontSize = levelDefinition.MarkerFontSize;
                markerCharacterScale = levelDefinition.MarkerCharacterScale;
                markerCharacterSpacingTwips = levelDefinition.MarkerCharacterSpacingTwips;
                levelJustification = levelDefinition.LevelJustification;
                levelSuffix = levelDefinition.LevelSuffix;
                pictureBulletId = levelDefinition.PictureBulletId;
                levelTabStops = levelDefinition.LevelTabStops;
            }

            bool markerVisible = pictureBulletId.HasValue || numberFormat != WordNumberFormat.None;
            bool ordered = pictureBulletId.HasValue ? false : numberFormat.HasValue
                ? numberFormat.Value != WordNumberFormat.Bullet && numberFormat.Value != WordNumberFormat.None
                : definition?.Style switch {
                    WordListStyle.Bulleted => false,
                    WordListStyle.BulletedChars => false,
                    _ => true,
                };
            return new ListInfo(level, ordered, markerVisible, start, numberFormat, levelText, leftIndentTwips, hangingIndentTwips, markerFontFamily, markerBold, markerItalic, markerColorHex, markerFontSize, levelJustification, levelSuffix, pictureBulletId, markerCharacterScale, markerCharacterSpacingTwips, levelTabStops, legalNumbering);
        }

        private static int? ParseOptionalInt32(string? value) {
            return int.TryParse(value, out int parsed) ? parsed : null;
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

        internal static IReadOnlyList<int> GetPictureBulletFallbackIds(WordDocument document) =>
            GetPictureBulletFallbackIds(BuildResolvedListMarkers(document).Values);

        internal static IReadOnlyList<int> GetPictureBulletFallbackIds(IEnumerable<ResolvedListMarker> markers) =>
            markers.Select(marker => marker.PictureBulletId)
                .Where(id => id.HasValue).Select(id => id!.Value).Distinct().ToArray();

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

        private static OfficeXmlNode ReadNumberingRoot(WordDocument document) =>
            WordPackageView.For(document).Main?.FirstPart(WordPackageView.NumberingRelationshipType)?.RootNamed(W, "numbering") ?? default;

        internal static Dictionary<int, ListNumberingDefinition> BuildListNumberingDefinitions(OfficeXmlNode numbering) {
            var result = new Dictionary<int, ListNumberingDefinition>();
            if (numbering.IsNone) return result;

            Dictionary<int, OfficeXmlNode> abstracts = WordListNumberingResolver.GetCanonicalAbstractDefinitions(numbering);
            var levelTabSnapshots = new Dictionary<OfficeXmlNode, OfficeXmlNode>();

            foreach (OfficeXmlNode instance in numbering.Children(W, "num")) {
                if (instance.WInt32("numId") is not int numberId) continue;
                int? abstractId = ReadChildInteger(instance, "abstractNumId");
                OfficeXmlNode abstractNum = abstractId.HasValue && abstracts.TryGetValue(abstractId.Value, out OfficeXmlNode foundAbstract)
                    ? foundAbstract : default;

                var startOverrides = new Dictionary<int, int>();
                var levelOverrides = new Dictionary<int, OfficeXmlNode>();
                foreach (OfficeXmlNode levelOverride in instance.Children(W, "lvlOverride")) {
                    if (levelOverride.WInt32("ilvl") is not int index) continue;
                    if (ReadChildInteger(levelOverride, "startOverride") is int start && !startOverrides.ContainsKey(index))
                        startOverrides.Add(index, start);
                    OfficeXmlNode overrideLevel = levelOverride.WChild("lvl");
                    if (overrideLevel.Exists && !levelOverrides.ContainsKey(index)) levelOverrides.Add(index, overrideLevel);
                }

                var levels = new Dictionary<int, ListLevelDefinition>();
                foreach (OfficeXmlNode level in abstractNum.Children(W, "lvl")) {
                    if (level.WInt32("ilvl") is not int index || levels.ContainsKey(index)) continue;
                    OfficeXmlNode effectiveLevel = levelOverrides.TryGetValue(index, out OfficeXmlNode replacement) ? replacement : level;
                    levels.Add(index, CreateLevelDefinition(index, effectiveLevel, levelTabSnapshots,
                        ReadChildInteger(level, "start") ?? 1, ReadChildInteger(level, "lvlRestart")));
                }
                foreach (var levelOverride in levelOverrides) {
                    if (!levels.ContainsKey(levelOverride.Key))
                        levels.Add(levelOverride.Key, CreateLevelDefinition(levelOverride.Key, levelOverride.Value, levelTabSnapshots));
                }

                result[numberId] = new ListNumberingDefinition(numberId, abstractNum.WInt32("abstractNumId"),
                    WordListStyles.MatchStyle(abstractNum.ChildVal("tmpl")), startOverrides, levels);
            }
            return result;
        }

        private static int? ReadChildInteger(OfficeXmlNode parent, string name) => parent.WChild(name).WInt32("val");

        private static ListLevelDefinition CreateLevelDefinition(int level, OfficeXmlNode effectiveLevel,
            Dictionary<OfficeXmlNode, OfficeXmlNode> levelTabSnapshots, int? abstractStart = null, int? restartLevel = null) {
            // A full w:lvlOverride replaces level formatting. w:startOverride still controls the start.
            OfficeXmlNode indentation = effectiveLevel.WChild("pPr").WChild("ind");
            OfficeXmlNode markerProperties = effectiveLevel.WChild("rPr");
            if (!levelTabSnapshots.TryGetValue(effectiveLevel, out OfficeXmlNode levelTabStops)) {
                levelTabStops = CloneListLevelTabStops(effectiveLevel);
                levelTabSnapshots.Add(effectiveLevel, levelTabStops);
            }
            WordNumberFormat? format = WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(
                effectiveLevel.ChildVal("numFmt") ?? string.Empty, out WordNumberFormat parsedFormat) ? parsedFormat : null;
            WordListLevelSuffix? suffix = WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(
                effectiveLevel.ChildVal("suff") ?? string.Empty, out WordListLevelSuffix parsedSuffix) ? parsedSuffix : null;

            return new ListLevelDefinition(
                level: level,
                start: abstractStart ?? ReadChildInteger(effectiveLevel, "start") ?? 1,
                numberFormat: format,
                levelText: effectiveLevel.ChildVal("lvlText"),
                leftIndentTwips: ParseOptionalInt32(indentation.WAttr("left")),
                hangingIndentTwips: ParseOptionalInt32(indentation.WAttr("hanging")),
                sourceIndentation: indentation,
                markerFontFamily: ResolveListMarkerFontFamily(markerProperties),
                markerBold: ReadListMarkerOnOff(markerProperties.WChild("b")),
                markerItalic: ReadListMarkerOnOff(markerProperties.WChild("i")),
                markerColorHex: markerProperties.ChildVal("color"),
                markerFontSize: ResolveListMarkerFontSize(markerProperties),
                markerCharacterScale: OfficeXmlViewValues.ParseInt64(markerProperties.ChildVal("w")),
                markerCharacterSpacingTwips: ReadChildInteger(markerProperties, "spacing"),
                levelJustification: WordListLevel.ReadLevelJustification(effectiveLevel.ChildVal("lvlJc")),
                levelSuffix: suffix,
                pictureBulletId: ReadChildInteger(effectiveLevel, "lvlPicBulletId"),
                restartLevel: restartLevel,
                levelTabStops: levelTabStops,
                legalNumbering: ReadListMarkerOnOff(effectiveLevel.WChild("isLgl")) == true);
        }

        private static WordParagraph CreateListParagraph(WordDocument document, OfficeXmlNode paragraph) =>
            paragraph.Tree is { } tree ? WordParagraph.CreateOwned(document, tree, paragraph.Node) : document.ParagraphView(paragraph);

        private static IEnumerable<IEnumerable<WordParagraph>> EnumerateListStories(WordDocument document) {
            var seen = new HashSet<OfficeXmlNode>();
            IEnumerable<WordParagraph> EnumerateStory(OfficeXmlNode root) {
                if (root.IsNone) yield break;
                foreach (OfficeXmlNode paragraph in EnumerateParagraphs(root)) {
                    if (seen.Add(paragraph)) yield return CreateListParagraph(document, paragraph);
                }
            }

            OfficeXmlNode main = WordPackageView.For(document).Main?.Root ?? default;
            yield return EnumerateStory(main.WChild("body"));
            foreach (WordSection section in document.Sections) {
                foreach (WordHeaderFooter? story in new WordHeaderFooter?[] { section.Headers.Default, section.Headers.First,
                             section.Headers.Even, section.Footers.Default, section.Footers.First, section.Footers.Even }) {
                    if (story != null) yield return EnumerateStory(story.StoryRoot);
                }
            }
        }

        private static IEnumerable<OfficeXmlNode> EnumerateParagraphs(OfficeXmlNode root) =>
            WordFieldInventory.EnumerateFieldContent(root).Where(node => node.Is(W, "p") && node.IsModelElement());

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
                WordListLevelAlignment? levelJustification,
                WordListLevelSuffix? levelSuffix,
                int? pictureBulletId,
                int? restartLevel,
                OfficeXmlNode levelTabStops,
                bool legalNumbering) {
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
                LevelJustification = levelJustification;
                LevelSuffix = levelSuffix;
                PictureBulletId = pictureBulletId;
                RestartLevel = restartLevel;
                LevelTabStops = levelTabStops;
                LegalNumbering = legalNumbering;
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
            internal WordListLevelAlignment? LevelJustification { get; }
            internal WordListLevelSuffix? LevelSuffix { get; }
            internal int? PictureBulletId { get; }
            // Word uses the abstract level's restart rule and ignores it in a full override.
            internal int? RestartLevel { get; }
            internal bool LegalNumbering { get; }
            internal OfficeXmlNode LevelTabStops { get; }
        }

        private static double? ResolveListMarkerFontSize(OfficeXmlNode markerProperties) {
            string? value = markerProperties.ChildVal("sz");
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double halfPoints) ||
                halfPoints <= 0D ||
                double.IsNaN(halfPoints) ||
                double.IsInfinity(halfPoints)) {
                return null;
            }

            return halfPoints / 2D;
        }

        private static string? ResolveListMarkerFontFamily(OfficeXmlNode markerProperties) {
            OfficeXmlNode fonts = markerProperties.WChild("rFonts");
            return FirstNonWhiteSpace(fonts.WAttr("ascii"), fonts.WAttr("hAnsi"));
        }

        private static bool? ReadListMarkerOnOff(OfficeXmlNode value) =>
            value.IsNone ? null : value.WVal() is { } token ? ParseOnOff(token) : true;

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
