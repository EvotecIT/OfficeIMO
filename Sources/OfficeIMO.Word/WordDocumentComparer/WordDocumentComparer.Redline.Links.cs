using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Diff;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Links, fields and smart tags in the word diff. Word's compare writes a changed link as the runs of a HYPERLINK field,
    // since a w:ins or w:del can't hold a w:hyperlink: a link whose text changed keeps its field with the changed words
    // marked inside it, and a link to another address goes as a whole for a whole new one. Fields compare the same way.
    public static partial class WordDocumentComparer {
        private const char SpanKeySeparator = '\u001d';
        private const string SpanMark = "spanMark";
        private const int MaximumSpanDepth = 32;

        private sealed partial class RedlineStories {
            /// <summary>The links of both documents the word diff wrote as tracked field runs.</summary>
            internal HashSet<OfficeXmlNode> RewrittenLinks { get; } = new();
        }

        /// <summary>
        /// A link or field in a paragraph the word diff splits. Its start and its end are single items of the diff, each
        /// standing in the run list as a mark that is replaced with the link or the field's runs afterwards.
        /// </summary>
        private sealed class WordDiffSpan {
            internal WordDiffSpan(string id, string signature, int parent) {
                Id = id;
                Signature = signature;
                Parent = parent;
            }

            internal string Id { get; }
            internal string Signature { get; }
            /// <summary>The span this one is in, or -1.</summary>
            internal int Parent { get; }
            /// <summary>The hyperlink or simple field, or none for a field that is runs already.</summary>
            internal OfficeXmlNode Element { get; set; }
            internal List<OfficeXmlNode> StartRuns { get; } = new();
            internal List<OfficeXmlNode> EndRuns { get; } = new();
            internal OfficeXmlNode StartMark { get; set; }
            internal OfficeXmlNode EndMark { get; set; }
            /// <summary>What the tokens inside the span end in, so they match only inside the span paired with it.</summary>
            internal string KeySuffix { get; set; } = string.Empty;

            /// <summary>A number Word lays out anew for every page, so its stored text isn't a change.</summary>
            internal bool IsPageNumber => Signature.Split(' ')[0].ToUpperInvariant() is "PAGE" or "NUMPAGES" or "SECTION" or "SECTIONPAGES";
        }

        /// <summary>The runs and words of a paragraph, with its links and fields opened.</summary>
        private sealed class WordDiffContent {
            private readonly OfficeXmlNode _context;
            private readonly string _side;
            private readonly WordPartView? _part;
            private readonly List<OfficeXmlNode> _smartTags = new();
            private readonly List<int> _tokenSpans = new();

            private WordDiffContent(OfficeXmlNode paragraph, OfficeXmlNode context, string side) {
                _context = context;
                _side = side;
                _part = WordPackageView.OwnedPartContaining(paragraph);
            }

            internal List<OfficeXmlNode> Runs { get; } = new();
            internal List<WordDiffToken> Tokens { get; } = new();
            internal List<WordDiffSpan> Spans { get; } = new();

            /// <summary>
            /// Reads <paramref name="paragraph"/> without changing it, with marks made for <paramref name="context"/>'s
            /// tree; null when it holds content the word diff doesn't split.
            /// </summary>
            internal static WordDiffContent? Read(OfficeXmlNode paragraph, OfficeXmlNode context, bool source) {
                var content = new WordDiffContent(paragraph, context, source ? "s" : "t");
                return content.ReadChildren(paragraph, -1, 0) ? content : null;
            }

            private bool ReadChildren(OfficeXmlNode container, int parent, int depth) {
                if (depth > MaximumSpanDepth) return false;
                List<OfficeXmlNode> children = container.Children().ToList();
                var open = new List<int>();
                for (int index = 0; index < children.Count; index++) {
                    OfficeXmlNode child = children[index];
                    int span = open.Count > 0 ? open[open.Count - 1] : parent;
                    if (child.Is(W, "r")) {
                        if (HoldsFieldMarkup(child)) {
                            if (!ReadField(children, ref index, open, parent)) return false;
                            continue;
                        }
                        int run = Runs.Count;
                        Runs.Add(child);
                        if (!TryReadRunTokens(child, run, Tokens)) return false;
                        while (_tokenSpans.Count < Tokens.Count) _tokenSpans.Add(span);
                        continue;
                    }
                    if (child.NamespaceId != W) return false;
                    if (WordDiffNeutralParagraphChildren.Contains(child.LocalName) || child.LocalName is "smartTagPr" or "fldData") continue;
                    if (child.LocalName == "smartTag") {
                        _smartTags.Add(child);
                        if (!ReadChildren(child, span, depth + 1)) return false;
                        continue;
                    }
                    if (child.LocalName is not ("hyperlink" or "fldSimple")) return false;
                    WordDiffSpan added = AddSpan(child.LocalName == "hyperlink" ? WordHyperlinkField.Instruction(child, _part)
                        : NormalizeFieldInstruction(child.Attribute(W, "instr")), span);
                    added.Element = child;
                    int spanIndex = Spans.Count - 1;
                    if (!ReadChildren(child, spanIndex, depth + 1)) return false;
                    AddMark(added, start: false, spanIndex);
                }
                return true;
            }

            // The runs of a field up to its separator are its start, and the run with its end mark is its end. Marks whose
            // other half is in another paragraph, as a table of contents has, stand alone.
            private bool ReadField(List<OfficeXmlNode> children, ref int index, List<int> open, int parent) {
                var runs = new List<OfficeXmlNode>();
                var instruction = new System.Text.StringBuilder();
                int depth = 0;
                string? boundary = null;
                int next = index;
                for (; next < children.Count && boundary == null; next++) {
                    OfficeXmlNode run = children[next];
                    if (run.NamespaceId == W && WordDiffNeutralParagraphChildren.Contains(run.LocalName)) continue;
                    // The result of a field inside an instruction, such as the operand of an IF, is part of the instruction.
                    if (!run.Is(W, "r") || depth < 2 && !HoldsFieldMarkup(run)) {
                        if (depth == 0) break;
                        return false;
                    }
                    foreach (OfficeXmlNode content in run.Children()) {
                        if (content.Is(W, "rPr") || content.Is(W, "lastRenderedPageBreak")) continue;
                        if (boundary != null) return false;
                        if (content.Is(W, "instrText")) {
                            instruction.Append(content.InnerText);
                            continue;
                        }
                        if (!content.Is(W, "fldChar")) {
                            if (depth < 2) return false;
                            instruction.Append(content.InnerText);
                            continue;
                        }
                        string? kind = content.Attribute(W, "fldCharType");
                        if (kind == "begin" ? depth++ > 0 : depth > 1) instruction.Append('\u001f').Append(kind);
                        else if (kind != "begin") boundary = kind;
                        if (kind == "end" && depth > 1) depth--;
                    }
                    runs.Add(run);
                }

                index = next - 1;
                if (depth == 0 && boundary == "end" && open.Count > 0) {
                    int closed = open[open.Count - 1];
                    open.RemoveAt(open.Count - 1);
                    Spans[closed].EndRuns.AddRange(runs);
                    AddMark(Spans[closed], start: false, closed);
                    return true;
                }
                bool opens = depth == 1 && boundary == "separate";
                // A field without a result, or one that goes on in another paragraph, only pairs with one of the same shape.
                if (!opens) instruction.Append('\u001f').Append(boundary).Append(depth);
                WordDiffSpan span = AddSpan(NormalizeFieldInstruction(instruction.ToString()), open.Count > 0 ? open[open.Count - 1] : parent);
                span.StartRuns.AddRange(runs);
                if (opens) open.Add(Spans.Count - 1);
                return true;
            }

            private WordDiffSpan AddSpan(string signature, int parent) {
                var span = new WordDiffSpan(_side + Spans.Count.ToString(System.Globalization.CultureInfo.InvariantCulture), signature, parent);
                Spans.Add(span);
                AddMark(span, start: true, Spans.Count - 1);
                return span;
            }

            private void AddMark(WordDiffSpan span, bool start, int spanIndex) {
                OfficeXmlNode run = _context.CreateElement(W, "r");
                OfficeXmlNode mark = run.Append(run.CreateElement(W, SpanMark));
                mark.SetAttribute(W, "id", span.Id);
                mark.SetAttribute(W, "type", start ? "start" : "end");
                if (start) span.StartMark = run;
                else span.EndMark = run;
                Tokens.Add(new WordDiffToken(SpanMark + "\u001f" + (start ? "start" : "end"), null, mark, Runs.Count));
                _tokenSpans.Add(spanIndex);
                Runs.Add(run);
            }

            /// <summary>The keys the diff compares.</summary>
            internal string[] Keys() => Tokens.Select(static token => token.Key).ToArray();

            /// <summary>Limits the tokens in a link or field to matching inside the one paired with it.</summary>
            internal void LimitToSpans(string[] keys) {
                if (Spans.Count == 0) return;
                for (int index = 0; index < keys.Length; index++) {
                    if (_tokenSpans[index] < 0) continue;
                    if (!string.IsNullOrWhiteSpace(Tokens[index].Text) && Spans[_tokenSpans[index]].IsPageNumber) keys[index] = "pageNumber";
                    keys[index] += SpanKeySeparator + Spans[_tokenSpans[index]].KeySuffix;
                }
            }

            /// <summary>Puts the marks into the paragraph that was read, in place of its links, fields and smart tags.</summary>
            internal void Open() {
                foreach (WordDiffSpan span in Spans) {
                    if (span.Element.Exists) {
                        OfficeXmlNode parent = span.Element.Parent;
                        parent.InsertBefore(span.StartMark, span.Element);
                        foreach (OfficeXmlNode child in span.Element.Children().ToList()) {
                            if (!child.Is(W, "fldData")) parent.Tree!.MoveWithLeadingMarkup(child.Node, parent.Node, span.Element.Node);
                        }
                        parent.InsertBefore(span.EndMark, span.Element);
                        span.Element.Remove();
                    } else {
                        Replace(span.StartRuns, span.StartMark);
                        if (span.EndMark.Exists) Replace(span.EndRuns, span.EndMark);
                    }
                }
                foreach (OfficeXmlNode tag in _smartTags) UnwrapSmartTag(tag);

                static void Replace(List<OfficeXmlNode> runs, OfficeXmlNode mark) {
                    runs[0].Parent.InsertBefore(mark, runs[0]);
                    foreach (OfficeXmlNode run in runs) run.Remove();
                }
            }

            /// <summary>The runs <paramref name="mark"/> stands for, as live or deleted copies in the redline.</summary>
            internal IEnumerable<OfficeXmlNode> RunsFor(OfficeXmlNode mark, OfficeXmlNode context, bool deleted) {
                WordDiffSpan? span = SpanOf(mark);
                if (span == null) return Array.Empty<OfficeXmlNode>();
                bool start = mark.Attribute(W, "type") == "start";
                if (span.Element.Exists) {
                    if (span.Element.Is(W, "hyperlink")) RedlineStories.Active?.RewrittenLinks.Add(span.Element);
                    return CreateFieldRuns(context, span.Element.Is(W, "hyperlink") ? span.Signature : span.Element.Attribute(W, "instr") ?? string.Empty,
                        start, deleted, span.Element);
                }
                return (start ? span.StartRuns : span.EndRuns).Select(run => {
                    OfficeXmlNode copy = ImportWordDiffElement(context, run);
                    copy.Child(W, "rPr").RemoveChildren(W, "rPrChange");
                    if (deleted) MarkRunTextDeleted(copy);
                    return copy;
                });
            }

            internal WordDiffSpan? SpanOf(OfficeXmlNode mark) =>
                mark.Attribute(W, "id") is { Length: > 1 } id && id.StartsWith(_side, StringComparison.Ordinal) &&
                int.TryParse(id.Substring(1), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int index) &&
                index < Spans.Count ? Spans[index] : null;
        }

        private static bool HoldsFieldMarkup(OfficeXmlNode run) =>
            run.Child(W, "fldChar").Exists || run.Child(W, "instrText").Exists;

        /// <summary>The instruction with one space between its words. Spaces inside quotes are part of a name.</summary>
        private static string NormalizeFieldInstruction(string? instruction) {
            var text = new System.Text.StringBuilder();
            bool quoted = false;
            foreach (char character in instruction ?? string.Empty) {
                if (character == '"' && (text.Length == 0 || text[text.Length - 1] != '\\')) quoted = !quoted;
                if (quoted || !char.IsWhiteSpace(character)) text.Append(character);
                else if (text.Length > 0 && text[text.Length - 1] != ' ') text.Append(' ');
            }
            return text.ToString().TrimEnd();
        }

        private static void UnwrapSmartTag(OfficeXmlNode tag) {
            tag.RemoveChildren(W, "smartTagPr", keepLeadingMarkup: true);
            tag.Tree!.UnwrapElement(tag.Node);
        }

        /// <summary>
        /// Pairs the links and fields of two paragraphs, in order, by their instructions: one that points somewhere else has no
        /// partner, so it is replaced as a whole, as in Word's compare.
        /// </summary>
        private static void PairWordDiffSpans(WordDiffContent source, WordDiffContent target) {
            foreach (WordDiffContent content in new[] { source, target }) {
                foreach (WordDiffSpan span in content.Spans) span.KeySuffix = span.Id;
            }
            if (source.Spans.Count == 0 || target.Spans.Count == 0) return;
            OfficeDiffResult<string> diff = OfficeDiff.Compare(Signatures(source), Signatures(target), StringComparer.Ordinal);
            foreach (OfficeDiffEdit edit in diff.Edits) {
                if (edit.Operation is OfficeDiffOperation.Delete or OfficeDiffOperation.Insert) continue;
                for (int index = 0; index < edit.OldLength; index++) {
                    WordDiffSpan old = source.Spans[edit.OldStart + index], current = target.Spans[edit.NewStart + index];
                    // A field in a link pairs with one in the link's partner. A start without an end needs one like it.
                    if (old.EndMark.Exists != current.EndMark.Exists || ParentKey(source, old) != ParentKey(target, current)) continue;
                    old.KeySuffix = current.KeySuffix = "pair " + old.Id;
                }
            }

            static string[] Signatures(WordDiffContent content) => content.Spans.Select(static span => span.Signature).ToArray();
            static string ParentKey(WordDiffContent content, WordDiffSpan span) => span.Parent < 0 ? string.Empty : content.Spans[span.Parent].KeySuffix;
        }

        /// <summary>
        /// Replaces the marks the word diff left in <paramref name="paragraph"/>: a link or simple field nothing changed in is
        /// put back as it was, and every other one becomes its field runs, tracked as its mark was.
        /// </summary>
        private static void CloseWordDiffSpans(OfficeXmlNode paragraph, WordDiffContent source, WordDiffContent target) {
            if (source.Spans.Count == 0 && target.Spans.Count == 0) return;
            List<OfficeXmlNode> marks = paragraph.DescendantElements(W, SpanMark).ToList();
            var ends = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            foreach (OfficeXmlNode mark in marks) {
                if (mark.Attribute(W, "type") == "end" && mark.Attribute(W, "id") is { } id) ends[id] = mark;
            }

            // Inner links and fields close before the ones around them.
            for (int index = marks.Count - 1; index >= 0; index--) {
                OfficeXmlNode mark = marks[index];
                if (mark.Attribute(W, "type") != "start" || target.SpanOf(mark) is not { Element.Exists: true } span ||
                    !ends.TryGetValue(span.Id, out OfficeXmlNode end) || end.Parent.Parent != mark.Parent.Parent || IsRevisionElement(mark.Parent.Parent)) {
                    continue;
                }
                var content = new List<OfficeXmlNode>();
                for (OfficeXmlNode node = mark.Parent.NextSibling; node.Exists && node != end.Parent; node = node.NextSibling) content.Add(node);
                if (content.Any(HoldsRunRevision)) continue;
                OfficeXmlNode start = mark.Parent;
                start.Parent.InsertBefore(span.Element, start);
                foreach (OfficeXmlNode node in content) start.Tree!.MoveWithLeadingMarkup(node.Node, span.Element.Node, OfficeXmlTree.NoNode);
                start.Remove();
                end.Parent.Remove();
            }

            foreach (OfficeXmlNode mark in marks) {
                OfficeXmlNode run = mark.Parent;
                if (run.Parent.IsNone) continue;
                bool deleted = source.SpanOf(mark) != null;
                foreach (OfficeXmlNode fieldRun in (deleted ? source : target).RunsFor(mark, run, deleted)) run.Parent.InsertBefore(fieldRun, run);
                run.Remove();
            }
            JoinAdjacentRevisions(paragraph);
        }

        /// <summary>Joins neighbouring revisions of one kind, author and date, so a changed link is one change with the words around it.</summary>
        private static void JoinAdjacentRevisions(OfficeXmlNode container) {
            for (OfficeXmlNode node = container.FirstChild; node.Exists; node = node.NextSibling) {
                if (!IsRevisionElement(node)) continue;
                while (node.NextSibling is { Exists: true } next && next.Is(W, node.LocalName) &&
                       next.Attribute(W, "author") == node.Attribute(W, "author") && next.Attribute(W, "date") == node.Attribute(W, "date")) {
                    foreach (OfficeXmlNode child in next.Children().ToList()) node.Tree!.MoveWithLeadingMarkup(child.Node, node.Node, OfficeXmlTree.NoNode);
                    next.Remove();
                }
            }
        }

        private static bool IsRevisionElement(OfficeXmlNode node) =>
            node.NamespaceId == W && node.LocalName is "ins" or "del" or "moveFrom" or "moveTo";

        /// <summary>Whether run content in or at <paramref name="node"/> is tracked. A text box has paragraphs of its own, so its text doesn't count.</summary>
        private static bool HoldsRunRevision(OfficeXmlNode node) {
            if (IsRevisionElement(node)) return true;
            foreach (OfficeXmlNode element in node.DescendantElements(excludeUnknownContent: false)) {
                if (!IsRevisionElement(element)) continue;
                bool boxed = false;
                for (OfficeXmlNode parent = element.Parent; parent.Exists && parent != node && !boxed; parent = parent.Parent) boxed = parent.Is(W, "txbxContent");
                if (!boxed) return true;
            }
            return false;
        }

        /// <summary>The runs that start a field, up to its separator, or the run that ends it.</summary>
        private static List<OfficeXmlNode> CreateFieldRuns(OfficeXmlNode context, string instruction, bool start, bool deleted, OfficeXmlNode field = default) {
            var runs = new List<OfficeXmlNode>();
            if (!start) {
                Add("fldChar").SetAttribute(W, "fldCharType", "end");
                return runs;
            }
            OfficeXmlNode begin = Add("fldChar");
            begin.SetAttribute(W, "fldCharType", "begin");
            foreach (string name in new[] { "fldLock", "dirty" }) {
                if (field.Attribute(W, name) is { } value) begin.SetAttribute(W, name, value);
            }
            OfficeXmlNode text = Add(deleted ? "delInstrText" : "instrText");
            text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            text.SetInnerText(instruction);
            Add("fldChar").SetAttribute(W, "fldCharType", "separate");
            return runs;

            OfficeXmlNode Add(string name) {
                OfficeXmlNode run = context.CreateElement(W, "r");
                runs.Add(run);
                return run.Append(run.CreateElement(W, name));
            }
        }

        private static void MarkRunTextDeleted(OfficeXmlNode run) {
            foreach (OfficeXmlNode text in run.Children().ToList()) {
                if (!text.Is(W, "t") && !text.Is(W, "instrText")) continue;
                OfficeXmlNode deleted = run.CreateElement(W, text.LocalName == "t" ? "delText" : "delInstrText");
                deleted.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                deleted.SetInnerText(text.InnerText);
                text.InsertAfterSelf(deleted);
                text.Remove();
            }
        }

        /// <summary>Whether two links go to the same place and show the same text.</summary>
        private static bool IsSameLink(OfficeXmlNode source, OfficeXmlNode target) =>
            source.InnerText == target.InnerText &&
            WordHyperlinkField.Instruction(source, WordPackageView.OwnedPartContaining(source)) ==
            WordHyperlinkField.Instruction(target, WordPackageView.OwnedPartContaining(target));

        /// <summary>
        /// Tracks links added to or removed from words that stay. The paragraph pass leaves such a paragraph alone, since
        /// its text is the same.
        /// </summary>
        private static void TrackLinksOnUnchangedText(List<OfficeXmlNode> sourceLinks, List<OfficeXmlNode> targetLinks,
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph,
            WordComparisonResult result, WordComparisonOptions options) {
            Dictionary<OfficeXmlNode, OfficeXmlNode>? sources = null;
            foreach (WordComparisonFinding finding in result.Findings) {
                if (finding.Scope != WordComparisonScope.Hyperlink || !ShouldTrackFinding(finding, options)) continue;
                OfficeXmlNode source = default, target = default;
                if (finding.ChangeKind == WordComparisonChangeKind.Deleted && finding.SourceIndex is int removed && removed >= 0 && removed < sourceLinks.Count) {
                    source = AncestorW(sourceLinks[removed], "p");
                    if (source.Exists) target = targetForSourceParagraph(source);
                } else if (finding.ChangeKind == WordComparisonChangeKind.Inserted && finding.TargetIndex is int added && added >= 0 && added < targetLinks.Count) {
                    target = AncestorW(targetLinks[added], "p");
                    if (!target.Exists) continue;
                    if (sources == null) {
                        sources = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
                        foreach (RedlineParagraphEntry entry in sourceParagraphs) {
                            if (targetForSourceParagraph(entry.Paragraph) is { Exists: true } match) sources[match] = entry.Paragraph;
                        }
                    }
                    sources.TryGetValue(target, out source);
                }
                if (source.Exists && target.Exists && target.IsAttached && !HoldsRunRevision(target) && GetParagraphText(source) == GetParagraphText(target)) {
                    TryRewriteParagraphWithWordDiff(source, target, options);
                }
            }
        }

        /// <summary>
        /// Writes every link that still holds a tracked change as a field, as Word does, and opens smart tags around one, so
        /// each change stands in its paragraph where it can be accepted and rejected.
        /// </summary>
        private static void WriteChangedLinksAsFields(WordPackageView document) {
            if (document.Main is not { } main) return;
            var parts = new List<WordPartView> { main };
            foreach (string type in new[] { WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType,
                         WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType }) {
                parts.AddRange(main.Parts(type));
            }
            foreach (WordPartView part in parts) {
                if (part.Root.IsNone) continue;
                // Reversed, so a link inside another one is written first.
                foreach (OfficeXmlNode element in part.Root.DescendantElements(excludeUnknownContent: false)
                             .Where(static node => node.Is(W, "hyperlink") || node.Is(W, "smartTag")).Reverse().ToArray()) {
                    if (!element.IsAttached || !element.Children().ToList().Any(HoldsRunRevision)) continue;
                    if (element.Is(W, "smartTag")) UnwrapSmartTag(element);
                    else WriteLinkAsField(element, part);
                }
            }
        }

        private static void WriteLinkAsField(OfficeXmlNode link, WordPartView part) {
            string instruction = WordHyperlinkField.Instruction(link, part);
            List<OfficeXmlNode> content = link.Children().ToList().Where(static child => !IsParagraphNeighbor(child)).ToList();
            OfficeXmlNode first = content[0], last = content[content.Count - 1];
            // A link that is one change as a whole takes its field marks along; any other keeps them.
            bool whole = IsRevisionElement(first) && content.All(child => child.Is(W, first.LocalName));
            bool deleted = whole && first.LocalName == "del";
            OfficeXmlNode start = whole ? first : link, end = whole ? last : link;
            OfficeXmlNode beforeFirst = whole ? first.FirstChild : link.FirstChild;
            foreach (OfficeXmlNode run in CreateFieldRuns(link, instruction, start: true, deleted)) start.InsertBefore(run, beforeFirst);
            foreach (OfficeXmlNode run in CreateFieldRuns(link, instruction, start: false, deleted)) end.Append(run);
            OfficeXmlNode parent = link.Parent;
            link.Tree!.UnwrapElement(link.Node);
            JoinAdjacentRevisions(parent);
        }
    }
}
