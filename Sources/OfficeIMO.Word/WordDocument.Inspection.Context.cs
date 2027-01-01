using System.Threading;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private sealed class InspectionExpansionContext {
            internal InspectionExpansionContext(IReadOnlyDictionary<string, string?> paragraphStyleNames,
                IReadOnlyDictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> listMarkers) {
                ParagraphStyleNames = paragraphStyleNames;
                ListMarkers = listMarkers;
            }

            internal HashSet<string> ActiveNoteKeys { get; } = new(StringComparer.Ordinal);
            internal bool IncludeImageBytes { get; set; } = true;
            /// <summary>Skips formatting, tab stops and images.</summary>
            internal bool TextStructureOnly { get; set; }
            internal WordContentControlExpansion ContentControls { get; set; }
            /// <summary>Lists equations as runs of text. The public snapshot leaves them out.</summary>
            internal bool Equations { get; set; }
            /// <summary>Gives a converter the markup of each block, run and cell. The public snapshot holds none.</summary>
            internal bool KeepSource { get; set; }
            // A Reader inspection can still resolve authored roles when the styles part is absent.
            internal OfficeXmlNode? ReaderStyles { get; set; }
            internal CancellationToken CancellationToken { get; set; }
            internal IReadOnlyDictionary<string, string?> ParagraphStyleNames { get; }
            internal IReadOnlyDictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> ListMarkers { get; }
            /// <summary>The style name each paragraph style identifier reads as.</summary>
            internal Dictionary<string, string?> ResolvedStyleNames { get; } = new(StringComparer.Ordinal);
            private Dictionary<string, int?> HeadingLevels { get; } = new(StringComparer.Ordinal);

            /// <summary>
            /// The heading level a paragraph's outline level or style gives it. Styles don't change during the
            /// inspection, so the level of each style is resolved once.
            /// </summary>
            internal int? HeadingLevelFor(OfficeXmlNode paragraph, string? styleId, OfficeXmlNode styles) {
                if (paragraph.WChild("pPr").WChild("outlineLvl").Exists) return HeadingLevel(ResolveAuthoredParagraphRole(paragraph, styles));
                string key = styleId ?? string.Empty;
                if (!HeadingLevels.TryGetValue(key, out int? level)) {
                    level = HeadingLevel(ResolveAuthoredParagraphRole(paragraph, styles));
                    HeadingLevels.Add(key, level);
                }
                return level;
            }

            private Dictionary<OfficeXmlNode, (string? Uri, string? Anchor)?> FieldLinks { get; } = new();

            /// <summary>The target of the HYPERLINK field whose result shows the run, or null. Word writes most links it
            /// adds to older documents, and links with tracked changes, as fields.</summary>
            internal (string? Uri, string? Anchor)? FieldLinkFor(OfficeXmlNode run, WordComplexFieldRunVisibility.FieldState? fields) {
                for (OfficeXmlNode simple = run.Exists ? run.Ancestor(WordXml.W, "fldSimple") : default; simple.Exists;
                     simple = simple.Ancestor(WordXml.W, "fldSimple"))
                    if (WordHyperlinkField.ReadTarget(simple.WAttr("instr")) is { } link) return link;
                for (; fields != null; fields = fields.Parent) {
                    if (!fields.IsResult || fields.BeginMarker.IsNone) continue;
                    if (!FieldLinks.TryGetValue(fields.BeginMarker, out (string? Uri, string? Anchor)? link)) {
                        OfficeXmlNode paragraph = fields.BeginMarker.Ancestor(WordXml.W, "p");
                        if (paragraph.Exists) WordHyperlinkField.ReadTargets(paragraph, FieldLinks);
                        if (!FieldLinks.TryGetValue(fields.BeginMarker, out link)) FieldLinks.Add(fields.BeginMarker, null);
                    }
                    if (link != null) return link;
                }
                return null;
            }

            private static int? HeadingLevel(ThemeTextRole? role) =>
                role >= ThemeTextRole.Heading1 && role <= ThemeTextRole.Heading9 ? (int)role.Value : null;

            private Dictionary<(string? CharacterStyleId, string? ParagraphStyleId, bool? Caps, bool? SmallCaps), WordCapsStyle> CapsStyles { get; } = new();

            /// <summary>Reuses resolved caps only within this read-only inspection; later inspections observe source edits.</summary>
            internal WordCapsStyle CapsStyleFor(WordParagraph paragraph) {
                var direct = paragraph.GetDirectCapsOverrides();
                if (direct.Caps.HasValue && direct.SmallCaps.HasValue)
                    return paragraph.ResolveEffectiveCapsStyle(direct);
                var key = (CharacterStyleId: paragraph.CharacterStyleId, ParagraphStyleId: paragraph.StyleId,
                    Caps: direct.Caps, SmallCaps: direct.SmallCaps);
                if (!CapsStyles.TryGetValue(key, out WordCapsStyle style)) {
                    style = paragraph.ResolveEffectiveCapsStyle(direct);
                    CapsStyles.Add(key, style);
                }
                return style;
            }

            private Dictionary<int, WordList>? _firstListByNumberId;
            private readonly Dictionary<int, string?> _listStyleNames = new();

            /// <summary>
            /// Same result as <see cref="WordParagraph.ListStyle"/>, which builds every list in the document for each
            /// call. The document is read-only for the inspection, so its lists are built once and the first list
            /// with each number id answers every paragraph that uses it.
            /// </summary>
            internal string? ListStyleNameFor(WordParagraph paragraph) {
                if (!paragraph.IsListItem) return null;
                int? numberId = paragraph._listNumberId;
                if (numberId == null || paragraph._document == null) return null;
                if (_firstListByNumberId == null) {
                    _firstListByNumberId = new Dictionary<int, WordList>();
                    foreach (WordList list in paragraph._document.Lists) {
                        if (!_firstListByNumberId.ContainsKey(list._numberId)) _firstListByNumberId.Add(list._numberId, list);
                    }
                }
                if (!_listStyleNames.TryGetValue(numberId.Value, out string? name)) {
                    name = _firstListByNumberId.TryGetValue(numberId.Value, out WordList? first) ? first.Style.ToString() : null;
                    _listStyleNames.Add(numberId.Value, name);
                }
                return name;
            }
        }
    }
}
