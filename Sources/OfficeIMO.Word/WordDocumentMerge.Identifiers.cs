using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    internal sealed partial class WordDocumentMerge {
        private const int MaxBookmarkNameLength = 40;
        private static readonly Regex FieldInstructionToken = new("\"[^\"]*\"|[^\\s\"]+", RegexOptions.CultureInvariant);

        /// <summary>
        /// Gives imported bookmarks new ids and renames bookmarks whose names already exist in the destination,
        /// updating hyperlinks and field instructions that target them.
        /// </summary>
        internal static void RemapBookmarks(IReadOnlyList<OfficeXmlNode> roots, DestinationIdentifiers identifiers) {
            var idMap = new Dictionary<string, string>(StringComparer.Ordinal);
            var nameMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            string MapId(string oldId) {
                if (!idMap.TryGetValue(oldId, out string? newId)) {
                    newId = identifiers.CreateBookmarkId();
                    idMap[oldId] = newId;
                }

                return newId;
            }

            foreach (OfficeXmlNode root in roots) {
                foreach (OfficeXmlNode start in EnumerateImportedReferences(root).Where(element => element.Is(W, "bookmarkStart"))) {
                    if (start.WAttr("id") is string oldId) {
                        start.SetAttribute(W, "id", MapId(oldId));
                    }

                    string? name = start.WAttr("name");
                    if (string.IsNullOrEmpty(name) || identifiers.TryUseBookmarkName(name!)) {
                        continue;
                    }

                    string renamed = identifiers.CreateBookmarkName(name!);
                    nameMap[name!] = renamed;
                    start.SetAttribute(W, "name", renamed);
                }
            }

            foreach (OfficeXmlNode root in roots) {
                foreach (OfficeXmlNode end in EnumerateImportedReferences(root).Where(element => element.Is(W, "bookmarkEnd"))) {
                    if (end.WAttr("id") is string oldId) {
                        end.SetAttribute(W, "id", MapId(oldId));
                    }
                }
            }

            if (nameMap.Count == 0) {
                return;
            }

            foreach (OfficeXmlNode root in roots) {
                foreach (OfficeXmlNode hyperlink in EnumerateImportedReferences(root).Where(element => element.Is(W, "hyperlink"))) {
                    if (hyperlink.WAttr("anchor") is string anchor && nameMap.TryGetValue(anchor, out string? renamed)) {
                        hyperlink.SetAttribute(W, "anchor", renamed);
                    }
                }

                foreach (OfficeXmlNode field in EnumerateImportedReferences(root).Where(element => element.Is(W, "fldSimple"))) {
                    if (field.WAttr("instr") is string instruction) {
                        field.SetAttribute(W, "instr", RenameBookmarkTokens(instruction, nameMap));
                    }
                }

                RewriteComplexBookmarkInstructions(root, nameMap);
            }
        }

        private sealed class FieldInstructionGroup {
            internal List<OfficeXmlNode> Codes { get; } = new();
            internal bool InInstruction { get; set; } = true;
        }

        private static void RewriteComplexBookmarkInstructions(OfficeXmlNode root, Dictionary<string, string> nameMap) {
            var fields = new Stack<FieldInstructionGroup>();
            foreach (OfficeXmlNode element in EnumerateImportedReferences(root)) {
                if (element.Is(W, "fldChar")) {
                    if (element.WAttr("fldCharType") == "begin") {
                        if (fields.Count > 0 && fields.Peek().InInstruction) fields.Peek().Codes.Add(default);
                        fields.Push(new FieldInstructionGroup());
                    } else if (element.WAttr("fldCharType") == "separate" && fields.Count > 0) {
                        RewriteFieldCodeRuns(fields.Peek(), nameMap);
                        fields.Peek().InInstruction = false;
                    } else if (element.WAttr("fldCharType") == "end" && fields.Count > 0) {
                        RewriteFieldCodeRuns(fields.Pop(), nameMap);
                    }
                } else if (element.Is(W, "instrText")) {
                    if (fields.Count > 0 && fields.Peek().InInstruction) fields.Peek().Codes.Add(element);
                    else if (fields.Count == 0) element.SetInnerText(RenameBookmarkTokens(element.InnerText, nameMap));
                }
            }
        }

        private static void RewriteFieldCodeRuns(FieldInstructionGroup field, Dictionary<string, string> nameMap) {
            if (!field.InInstruction || field.Codes.Count == 0) return;
            const string nested = " \u0001 ";
            string original = string.Concat(field.Codes.Select(x => x.Exists ? x.InnerText : nested));
            string rewritten = RenameBookmarkTokens(original, nameMap);
            if (string.Equals(original, rewritten, StringComparison.Ordinal)) return;
            int start = 0;
            while (start < original.Length && start < rewritten.Length && original[start] == rewritten[start]) start++;
            int suffix = 0;
            while (suffix < original.Length - start && suffix < rewritten.Length - start
                && original[original.Length - suffix - 1] == rewritten[rewritten.Length - suffix - 1]) suffix++;
            int end = original.Length - suffix;
            string replacement = rewritten.Substring(start, rewritten.Length - start - suffix);
            int offset = 0;
            bool inserted = false;
            foreach (OfficeXmlNode code in field.Codes) {
                string text = code.Exists ? code.InnerText : nested;
                int next = offset + text.Length;
                if (code.Exists && ((end == start && !inserted && offset <= start && start <= next)
                    || (next > start && offset < end))) {
                    int localStart = Math.Max(start - offset, 0);
                    int localEnd = Math.Min(end - offset, text.Length);
                    code.SetInnerText(text.Substring(0, localStart) + (inserted ? string.Empty : replacement) + text.Substring(localEnd));
                    inserted = true;
                }
                offset = next;
            }
        }

        private static string RenameBookmarkTokens(string instruction, Dictionary<string, string> nameMap) {
            MatchCollection tokens = FieldInstructionToken.Matches(instruction);
            if (tokens.Count < 2) return instruction;
            string kind = tokens[0].Value;
            int operand = -1;
            if (string.Equals(kind, "REF", StringComparison.OrdinalIgnoreCase)
                || string.Equals(kind, "PAGEREF", StringComparison.OrdinalIgnoreCase)
                || string.Equals(kind, "NOTEREF", StringComparison.OrdinalIgnoreCase)) {
                operand = 1;
            } else if (string.Equals(kind, "HYPERLINK", StringComparison.OrdinalIgnoreCase)) {
                for (int i = 1; i + 1 < tokens.Count; i++) {
                    if (string.Equals(tokens[i].Value, @"\l", StringComparison.OrdinalIgnoreCase)) { operand = i + 1; break; }
                }
            }
            if (operand < 0) return instruction;
            Match match = tokens[operand];
            string token = match.Value;
            bool quoted = token.Length >= 2 && token[0] == '"' && token[token.Length - 1] == '"';
            string bare = quoted ? token.Substring(1, token.Length - 2) : token;
            if (!nameMap.TryGetValue(bare, out string? renamed)) return instruction;
            string replacement = quoted ? "\"" + renamed + "\"" : renamed;
            return instruction.Substring(0, match.Index) + replacement + instruction.Substring(match.Index + match.Length);
        }

        /// <summary>
        /// Gives imported paragraphs and table rows new <c>w14:paraId</c> values where the destination already uses them.
        /// </summary>
        /// <returns>The replaced paragraph ids, keyed by their source value.</returns>
        internal static Dictionary<string, string> RemapParagraphIds(IReadOnlyList<OfficeXmlNode> roots, DestinationIdentifiers identifiers) {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode root in roots) {
                foreach (OfficeXmlNode element in EnumerateImportedReferences(root)) {
                    if (!element.Is(W, "p") && !element.Is(W, "tr")) continue;
                    string? value = WordXmlNodes.Attribute(element, W14, "paraId");
                    if (string.IsNullOrEmpty(value) || identifiers.ParagraphIds.Add(value!)) continue;
                    string replacement = identifiers.CreateParagraphId();
                    WordXmlNodes.SetAttribute(element, "w14", W14, "paraId", replacement);

                    map[value!] = replacement;
                }
            }

            return map;
        }

        /// <summary>
        /// The bookmark and paragraph identifiers a document's stories use, and those given to content on its way in.
        /// </summary>
        internal sealed class DestinationIdentifiers {
            private readonly Dictionary<OfficeXmlTree, WordElementFeed> _stories = new();
            private readonly Dictionary<string, List<OfficeXmlNode>> _bookmarks = new(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<(string Name, string? Type), List<OfficeXmlNode>> _headerReferences = new();
            private readonly Dictionary<string, int> _bookmarkSuffixes = new(StringComparer.OrdinalIgnoreCase);
            private readonly HashSet<string> _importedBookmarks = new(StringComparer.OrdinalIgnoreCase);
            private int _lastBookmarkId = -1;
            private uint _nextParagraphId;

            internal DestinationIdentifiers(WordPartView main) => Refresh(main);

            /// <summary>
            /// Takes in what the stories gained since the last call. Elements read earlier are not read again unless an
            /// attribute of one changed, so appending many documents doesn't read the growing document for each.
            /// </summary>
            internal void Refresh(WordPartView main) {
                _importedBookmarks.Clear();
                var current = new HashSet<OfficeXmlTree>();
                Read(main);
                foreach (string type in new[] { WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType,
                    WordPackageView.CommentsRelationshipType, WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType }) {
                    foreach (WordPartView part in main.Parts(type)) Read(part);
                }
                foreach (OfficeXmlTree tree in _stories.Keys.Where(tree => !current.Contains(tree)).ToList()) {
                    _stories.Remove(tree);
                    Forget(tree);
                }

                // A removed bookmark may have held the last possible id.
                if (_lastBookmarkId == int.MaxValue) {
                    _lastBookmarkId = _stories.Keys.SelectMany(tree => new OfficeXmlNode(tree, tree.Root).DescendantElements())
                        .Where(node => node.Is(W, "bookmarkStart") || node.Is(W, "bookmarkEnd"))
                        .Select(node => ParseId(node.WAttr("id"))).DefaultIfEmpty(-1).Max();
                }

                void Read(WordPartView part) {
                    if (part.Root.Tree is { } tree && current.Add(tree)) this.Read(tree);
                }
            }

            private void Forget(OfficeXmlTree tree) {
                foreach (List<OfficeXmlNode> bookmarks in _bookmarks.Values) bookmarks.RemoveAll(node => ReferenceEquals(node.Tree, tree));
                foreach (List<OfficeXmlNode> references in _headerReferences.Values) references.RemoveAll(node => ReferenceEquals(node.Tree, tree));
            }

            private void Read(OfficeXmlTree tree) {
                bool known = _stories.TryGetValue(tree, out WordElementFeed feed);
                int first = feed.Advance(tree);
                _stories[tree] = feed;
                // Identifiers changed in place: read the whole story again.
                if (known && first == 0) Forget(tree);
                for (int node = first; node < tree.NodeCount; node++) {
                    if (tree.KindOf(node) != OfficeXmlTreeNodeKind.Element) continue;
                    var element = new OfficeXmlNode(tree, node);
                    if (element.NamespaceId != W) continue;
                    switch (element.LocalName) {
                        case "bookmarkStart":
                            if (element.WAttr("name") is string name) Add(_bookmarks, name, element);
                            _lastBookmarkId = Math.Max(_lastBookmarkId, ParseId(element.WAttr("id")));
                            break;
                        case "bookmarkEnd":
                            _lastBookmarkId = Math.Max(_lastBookmarkId, ParseId(element.WAttr("id")));
                            break;
                        case "p":
                        case "tr":
                            if (WordXmlNodes.Attribute(element, W14, "paraId") is string id) ParagraphIds.Add(id);
                            break;
                        case "headerReference":
                        case "footerReference":
                            Add(_headerReferences, (element.LocalName, element.WAttr("type")), element);
                            break;
                    }
                }

                static void Add<TKey>(Dictionary<TKey, List<OfficeXmlNode>> elements, TKey key, OfficeXmlNode element) where TKey : notnull {
                    if (!elements.TryGetValue(key, out List<OfficeXmlNode>? found)) elements.Add(key, found = new List<OfficeXmlNode>(1));
                    found.Add(element);
                }
            }

            // Ids of removed paragraphs stay reserved; a new id is always free.
            internal HashSet<string> ParagraphIds { get; } = new(StringComparer.OrdinalIgnoreCase);

            /// <summary>Whether a section of the document itself, not of content being imported, has the header or footer.</summary>
            internal bool HasHeaderReference(string name, string type) =>
                _headerReferences.TryGetValue((name, type), out List<OfficeXmlNode>? references) && references.Exists(WordElementIndex.IsAttached);

            /// <summary>Reserves a bookmark name for imported content; false when the document or the content already uses it.</summary>
            internal bool TryUseBookmarkName(string name) =>
                !(_bookmarks.TryGetValue(name, out List<OfficeXmlNode>? bookmarks) && bookmarks.Exists(WordElementIndex.IsAttached)) &&
                _importedBookmarks.Add(name);

            internal string CreateBookmarkId() => (_lastBookmarkId = checked(_lastBookmarkId + 1)).ToString(CultureInfo.InvariantCulture);

            internal string CreateBookmarkName(string name) {
                if (!_bookmarkSuffixes.TryGetValue(name, out int suffix)) suffix = 1;
                for (; ; suffix++) {
                    string tail = "_" + suffix.ToString(CultureInfo.InvariantCulture);
                    string stem = name.Length + tail.Length > MaxBookmarkNameLength
                        ? name.Substring(0, Math.Max(0, MaxBookmarkNameLength - tail.Length))
                        : name;
                    string candidate = stem + tail;
                    if (!TryUseBookmarkName(candidate)) continue;
                    _bookmarkSuffixes[name] = suffix + 1;
                    return candidate;
                }
            }

            internal string CreateParagraphId() {
                // Paragraph ids must stay below 0x80000000.
                string candidate;
                do {
                    _nextParagraphId = _nextParagraphId >= 0x7FFFFFFFU ? 1U : _nextParagraphId + 1U;
                    candidate = _nextParagraphId.ToString("X8", CultureInfo.InvariantCulture);
                } while (!ParagraphIds.Add(candidate));

                return candidate;
            }

            private static int ParseId(string? value) {
                if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed)) {
                    return parsed;
                }

                return -1;
            }
        }
    }
}
