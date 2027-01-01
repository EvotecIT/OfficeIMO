using System.Runtime.CompilerServices;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private const int MaxNativeStyleChainDepth = 256;
        private const int MaxNativeCachedStyleReferences = 1_000_000;
        private static readonly ConditionalWeakTable<WordDocument, NativeStyleLookupCache> NativeStyleLookupCaches = new();

        private sealed class NativeStyleLookupCache {
            internal NativeStyleIndex ParagraphStyles { get; } = new();
            internal NativeStyleIndex CharacterStyles { get; } = new();
            internal NativeStyleIndex TableStyles { get; } = new();
            internal Dictionary<string, IReadOnlyList<OfficeXmlNode>> ParagraphChains { get; } = new(StringComparer.Ordinal);
            internal Dictionary<string, IReadOnlyList<OfficeXmlNode>> CharacterChains { get; } = new(StringComparer.Ordinal);
            internal Dictionary<string, IReadOnlyList<OfficeXmlNode>> TableChains { get; } = new(StringComparer.Ordinal);
            internal Dictionary<string, NativeParagraphStyleDefaults> ParagraphDefaults { get; } = new(StringComparer.Ordinal);
            internal Dictionary<string, NativeCharacterStyleDefaults> CharacterDefaults { get; } = new(StringComparer.Ordinal);
            internal string? DefaultParagraphStyleId { get; }
            internal string? DefaultTableStyleId { get; }
            internal string? HyperlinkStyleId { get; }
            internal OfficeXmlNode RunDefaults { get; }
            internal Dictionary<OfficeXmlNode, bool> NumberingOverrides { get; } = new();
            internal HashSet<OfficeXmlNode>? TableOfContentsLinks { get; set; }
            internal double TabRoomInMargin { get; set; }
            internal bool DefinesNormalTable => DefaultTableStyleId != null || TableStyles.ContainsKey("TableNormal");
            private int _cachedStyleReferenceCount;

            internal NativeStyleLookupCache(WordStyleCatalog styles) {
                RunDefaults = styles.DocumentDefaultsNode().WChild("rPrDefault").WChild("rPr");
                string? defaultParagraphStyleId = null;
                string? defaultTableStyleId = null;
                string? normalStyleId = null;
                foreach (WordStyleDefinitionsReader.StyleDefinition style in styles.Definitions) {
                    string? styleId = style.StyleId;
                    if (string.IsNullOrEmpty(styleId)) {
                        continue;
                    }

                    if (IsNativeStyleType(style, "paragraph")) {
                        if (!ParagraphStyles.ContainsKey(styleId!)) {
                            ParagraphStyles.Add(styleId!, style);
                            if (defaultParagraphStyleId == null && style.IsDefault) {
                                defaultParagraphStyleId = styleId;
                            }
                            if (normalStyleId == null && string.Equals(style.Name, "Normal", StringComparison.OrdinalIgnoreCase)) {
                                normalStyleId = styleId;
                            }
                        }
                    } else if (IsNativeStyleType(style, "character") && !CharacterStyles.ContainsKey(styleId!)) {
                        CharacterStyles.Add(styleId!, style);
                        if (HyperlinkStyleId == null && string.Equals(style.Name, "Hyperlink", StringComparison.OrdinalIgnoreCase))
                            HyperlinkStyleId = styleId;
                    } else if (string.Equals(style.Type, "table", StringComparison.Ordinal) && !TableStyles.ContainsKey(styleId!)) {
                        TableStyles.Add(styleId!, style);
                        if (defaultTableStyleId == null && style.IsDefault) {
                            defaultTableStyleId = styleId;
                        }
                    }
                }

                // A document that marks no default paragraph style still takes Word's built-in one, known by its name.
                DefaultParagraphStyleId = defaultParagraphStyleId ?? normalStyleId;
                DefaultTableStyleId = defaultTableStyleId;
            }

            internal static void CheckStyleChainDepth(int depth) {
                if (depth > MaxNativeStyleChainDepth) {
                    throw new System.IO.InvalidDataException($"Word style inheritance depth exceeds the native PDF limit of {MaxNativeStyleChainDepth}.");
                }
            }

            /// <summary>Keeps a chain for later lookups. Word documents stay far below the limit; chains past it are read again each time.</summary>
            internal void KeepStyleChain(Dictionary<string, IReadOnlyList<OfficeXmlNode>> chains, string styleId, IReadOnlyList<OfficeXmlNode> chain) {
                if (chain.Count > MaxNativeCachedStyleReferences - _cachedStyleReferenceCount) return;
                _cachedStyleReferenceCount += chain.Count;
                chains[styleId] = chain;
            }

            // A paragraph that names a missing style, or a style of another type, takes the default paragraph style.
            internal string? ResolveParagraphStyleId(string? styleId) =>
                string.IsNullOrWhiteSpace(styleId) || DefaultParagraphStyleId != null && !ParagraphStyles.ContainsKey(styleId!)
                    ? DefaultParagraphStyleId : styleId;

            /// <summary>The style a table uses: the default one when it names none, or one the document does not have. Frames keep their reserved name.</summary>
            internal string? ResolveTableStyleId(string? styleId) =>
                string.IsNullOrWhiteSpace(styleId) || DefaultTableStyleId != null && styleId != NativeFrameTableStyleId && !TableStyles.ContainsKey(styleId!)
                    ? DefaultTableStyleId : styleId;
        }

        private static NativeStyleLookupCache? GetNativeStyleLookupCache(WordDocument? document) {
            if (document == null) {
                return null;
            }

            return NativeStyleLookupCaches.GetValue(
                document,
                current => new NativeStyleLookupCache(WordStyleCatalog.For(current)));
        }

        /// <summary>The run properties that the whole document starts from.</summary>
        private static OfficeXmlNode GetNativeRunDefaults(WordDocument? document) => GetNativeStyleLookupCache(document)?.RunDefaults ?? default;

        private static void ResetNativeStyleLookupCache(WordDocument document, WordPdfExportOptions? options) {
            NativeStyleLookupCaches.Remove(document);
            if (GetNativeStyleLookupCache(document) is { } cache) cache.TabRoomInMargin = MeasureNativeTabRoomInMargin(document, options);
        }

        // Matches the style type text case-insensitively, as the loaded-DOM type checks read it.
        private static bool IsNativeStyleType(WordStyleDefinitionsReader.StyleDefinition style, string type) =>
            string.Equals(style.Type, type, StringComparison.OrdinalIgnoreCase);

        /// <summary>Styles of one type by identifier; a style's properties are parsed only when a lookup returns it.</summary>
        private sealed class NativeStyleIndex {
            private readonly Dictionary<string, WordStyleDefinitionsReader.StyleDefinition> _styles = new(StringComparer.Ordinal);

            internal bool ContainsKey(string styleId) => _styles.ContainsKey(styleId);

            internal void Add(string styleId, WordStyleDefinitionsReader.StyleDefinition style) => _styles.Add(styleId, style);


            internal bool TryGetValue(string styleId, out OfficeXmlNode style) {
                if (_styles.TryGetValue(styleId, out WordStyleDefinitionsReader.StyleDefinition? definition)) {
                    style = definition.ElementNode();
                    return true;
                }
                style = default;
                return false;
            }
        }
    }
}
