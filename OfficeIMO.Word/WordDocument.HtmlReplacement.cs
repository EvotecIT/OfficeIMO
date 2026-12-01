using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Replaces each occurrence of text in consecutive body paragraphs with a block-level
        /// AltChunk at the match location, splitting a paragraph when necessary.
        /// </summary>
        /// <param name="textToFind">Text to search for.</param>
        /// <param name="htmlContent">HTML fragment to insert.</param>
        /// <param name="type">Optional format type of the fragment.</param>
        /// <param name="stringComparison">String comparison option for the search.</param>
        /// <returns>The number of replacements performed.</returns>
        /// <exception cref="NotSupportedException">
        /// A match intersects content that cannot be split or removed as body text, such as
        /// a field, content control, revision, or explicit page or column break. The operation
        /// also rejects a match that would move a paragraph's page-break-before boundary.
        /// </exception>
        public int ReplaceTextWithHtmlFragment(string textToFind, string htmlContent,
            WordAlternativeFormatImportPartType type = WordAlternativeFormatImportPartType.Html,
            StringComparison stringComparison = StringComparison.OrdinalIgnoreCase) {
            if (string.IsNullOrEmpty(textToFind)) {
                throw new ArgumentNullException(nameof(textToFind));
            }

            WordPartView mainPart = WordEmbeddedDocument.GetMainPart(this);
            OfficeXmlNode document = mainPart.RootNamed(W, "document");
            OfficeXmlNode body = document.WChild("body");
            if (body.IsNone) {
                return 0;
            }

            // Plan all edits first so an unsupported match leaves both document XML and parts intact.
            var matches = new List<HtmlFragmentMatch>();
            var paragraphs = new List<WordParagraph>();
            foreach (OfficeXmlNode block in body.Children()) {
                if (block.Is(W, "p") && block.IsModelElement()) {
                    paragraphs.AddRange(this.ConvertParagraphNodeToWordParagraphs(block));
                } else {
                    CollectHtmlFragmentMatches(paragraphs, textToFind, stringComparison, matches);
                    paragraphs.Clear();
                }
            }
            CollectHtmlFragmentMatches(paragraphs, textToFind, stringComparison, matches);

            if (matches.Count == 0) {
                return 0;
            }

            EnsureMatchesOutsideComplexFields(body, matches);
            OfficeXmlNode styles = mainPart.FirstPart(WordPackageView.StylesRelationshipType)?.RootNamed(W, "styles") ?? default;
            if (styles.IsNone)
                styles = mainPart.FirstPart(WordPackageView.StylesWithEffectsRelationshipType)?.RootNamed(W, "styles") ?? default;
            EnsureHtmlFragmentsPreservePageBreaks(matches, styles);

            var fragments = new List<(OfficeXmlNode Anchor, string Id)>(matches.Count);
            var linkSplits = new string?[matches.Count];
            var changedLinkIds = new HashSet<string>(StringComparer.Ordinal);
            var authoredLinks = mainPart.Relationships.Where(link => link.Type == WordPackageView.HyperlinkRelationshipType)
                .ToDictionary(link => link.Id, StringComparer.Ordinal);
            try {
                for (int index = matches.Count - 1; index >= 0; index--) {
                    OfficeXmlNode anchor = WordEmbeddedDocument.CreateAnchor(this, mainPart, body, htmlContent, type, out string id);
                    fragments.Add((anchor, id));
                    OfficeXmlNode hyperlink = matches[index].Slices[0].Node.Parent.Parent;
                    if (hyperlink.Is(W, "hyperlink") && hyperlink.Attribute(R, "id") is string linkId) {
                        if (!authoredLinks.TryGetValue(linkId, out WordPartRelationship authoredLink) || authoredLink.Target == null) {
                            throw UnsupportedHtmlFragmentMatch();
                        }
                        string copy = mainPart.AddHyperlinkRelationship(authoredLink.Target, authoredLink.IsExternal);
                        linkSplits[index] = copy;
                        changedLinkIds.Add(copy);
                    }
                }

                // Keeping the original prefix attached preserves the offsets of earlier matches.
                if (_ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
                for (int index = 0; index < fragments.Count; index++) {
                    int matchIndex = matches.Count - index - 1;
                    ReplaceHtmlFragmentMatch(matches[matchIndex], fragments[index].Anchor, linkSplits[matchIndex], changedLinkIds);
                }
            } catch {
                foreach (var fragment in fragments) {
                    if (fragment.Anchor.Parent.IsNone) {
                        mainPart.DiscardAlternativeFormatPart(fragment.Id);
                    }
                }
                throw;
            } finally {
                if (changedLinkIds.Count > 0) {
                    changedLinkIds.ExceptWith(RelationshipIds(document));
                    mainPart.DiscardHyperlinkRelationships(changedLinkIds);
                }
            }

            return matches.Count;
        }

        /// <summary>
        /// Inserts an HTML fragment after the specified paragraph.
        /// </summary>
        /// <param name="paragraph">Paragraph after which the fragment should be inserted.</param>
        /// <param name="htmlContent">HTML content to insert.</param>
        /// <param name="type">Optional format type of the fragment.</param>
        /// <returns>The created <see cref="WordEmbeddedDocument"/>.</returns>
        public WordEmbeddedDocument AddEmbeddedFragmentAfter(WordParagraph paragraph,
            string htmlContent, WordAlternativeFormatImportPartType type = WordAlternativeFormatImportPartType.Html) {
            ArgumentNullException.ThrowIfNull(paragraph);
            if (!ReferenceEquals(paragraph._document, this))
                throw new InvalidOperationException("The supplied paragraph belongs to a different document.");
            OfficeXmlNode source = paragraph.ParagraphNode;
            if (source.Parent.IsNone) throw new InvalidOperationException("The paragraph must be attached before adding a fragment.");
            WordPartView main = WordEmbeddedDocument.GetMainPart(this);
            OfficeXmlNode fragment = WordEmbeddedDocument.CreateAnchor(this, main, source.Parent, htmlContent, type, out string id);
            try {
                paragraph.MarkInlineEdit(source);
                source.InsertAfterSelf(fragment);
                return new WordEmbeddedDocument(this, fragment);
            } catch {
                if (fragment.Parent.Exists) fragment.Remove();
                main.DiscardAlternativeFormatPart(id);
                throw;
            }
        }

        private static void CollectHtmlFragmentMatches(List<WordParagraph> paragraphs, string searched, StringComparison comparison,
            List<HtmlFragmentMatch> matches) {
            if (paragraphs.Count == 0) return;

            string[] texts = paragraphs.Select(paragraph => paragraph.Text).ToArray();
            foreach (WordTextSegment segment in SearchText(texts, searched, comparison)) {
                WordParagraph first = paragraphs[segment.BeginIndex];
                OfficeXmlNode last = paragraphs[segment.EndIndex].ParagraphNode;
                var slices = new List<HtmlFragmentTextSlice>();
                for (int index = segment.BeginIndex; index <= segment.EndIndex; index++) {
                    int begin = index == segment.BeginIndex ? segment.BeginChar : 0;
                    int end = index == segment.EndIndex ? segment.EndChar + 1 : texts[index].Length;
                    if (begin < end) CollectHtmlFragmentSlices(paragraphs[index], begin, end, slices);
                }

                var followingParagraphs = new List<OfficeXmlNode>();
                OfficeXmlNode current = first.ParagraphNode;
                while (true) {
                    if (current.WChild("pPr").DescendantElements().Any(element =>
                        element.NamespaceId == W && (element.LocalName == "numberingChange" || TryGetRevisionType(element.LocalName, out _))))
                        throw UnsupportedHtmlFragmentMatch();
                    if (current == last) break;
                    current = current.NextSibling;
                    if (!current.Is(W, "p")) throw UnsupportedHtmlFragmentMatch();
                    followingParagraphs.Add(current);
                }
                matches.Add(new HtmlFragmentMatch(first, followingParagraphs, slices));
            }
        }

        private static void CollectHtmlFragmentSlices(WordParagraph paragraph, int begin, int end,
            List<HtmlFragmentTextSlice> slices) {
            int offset = 0;
            OfficeXmlNode block = paragraph.ParagraphNode;
            OfficeXmlNode run = paragraph.InlineRunNode;
            OfficeXmlNode hyperlink = paragraph.InlineHyperlinkNode;
            if (run.Is(W, "r") && run.Parent == block) {
                CollectRun(run);
            } else if (hyperlink.Is(W, "hyperlink") && hyperlink.Parent == block &&
                !hyperlink.ModelDescendants("fldChar").Any()) {
                foreach (OfficeXmlNode child in hyperlink.Children()) {
                    if (child.Is(W, "r") && child.IsModelElement()) CollectRun(child);
                    else CollectLeaf(child);
                }
            } else {
                throw UnsupportedHtmlFragmentMatch();
            }

            if (offset < end) throw UnsupportedHtmlFragmentMatch();

            void CollectRun(OfficeXmlNode source) {
                // A hidden comment run contributes no text even when it contains a visible text element.
                if (WordParagraph.ReadVisibleText(source).Length == 0) return;
                foreach (OfficeXmlNode child in source.Children()) CollectLeaf(child);
            }

            void CollectLeaf(OfficeXmlNode child) {
                int nextOffset = offset + WordParagraph.ReadVisibleText(child).Length;
                if (nextOffset > offset && nextOffset > begin && offset < end) {
                    if (!child.Parent.Is(W, "r") || child.Parent.WChild("rPr").WChild("rPrChange").Exists ||
                        child.NamespaceId != W || !child.IsModelElement() ||
                        child.LocalName is not ("t" or "tab" or "ptab" or "cr" or "noBreakHyphen" or "softHyphen") &&
                        !(child.LocalName == "br" && child.WAttr("type") is null or "textWrapping"))
                        throw UnsupportedHtmlFragmentMatch();
                    slices.Add(new HtmlFragmentTextSlice(child, Math.Max(begin - offset, 0), Math.Min(end, nextOffset) - offset));
                }
                offset = nextOffset;
            }
        }

        private static void EnsureMatchesOutsideComplexFields(OfficeXmlNode body, List<HtmlFragmentMatch> matches) {
            if (!body.ModelDescendants("fldChar").Any()) return;
            var matchingRuns = new HashSet<OfficeXmlNode>(matches.SelectMany(match => match.Slices).Select(slice => slice.Node.Parent));
            int depth = 0;
            foreach (OfficeXmlNode run in body.ModelDescendants("r")) {
                if (run.Ancestors().Any(node => node.NamespaceId == W && node.LocalName is "txbxContent" or "del" or "moveFrom"))
                    continue;

                bool isFieldRun = depth > 0;
                foreach (OfficeXmlNode marker in run.ModelChildren("fldChar")) {
                    isFieldRun = true;
                    string? type = marker.WAttr("fldCharType");
                    if (type == "begin") depth++;
                    else if (type == "end" && depth > 0) depth--;
                }
                if (isFieldRun && matchingRuns.Contains(run)) throw UnsupportedHtmlFragmentMatch();
            }
        }

        private static void EnsureHtmlFragmentsPreservePageBreaks(List<HtmlFragmentMatch> matches, OfficeXmlNode styles) {
            foreach (HtmlFragmentMatch match in matches) {
                match.HasPageBreakBefore = HasEffectiveHtmlFragmentPageBreakBefore(match.FirstParagraph.ParagraphNode, styles);
                if ((match.HasPageBreakBefore && !HasHtmlFragmentPrefix(match.Slices[0])) ||
                    match.FollowingParagraphs.Any(paragraph => HasEffectiveHtmlFragmentPageBreakBefore(paragraph, styles)))
                    throw UnsupportedHtmlFragmentMatch();
            }
        }

        private static bool HasEffectiveHtmlFragmentPageBreakBefore(OfficeXmlNode paragraph, OfficeXmlNode styles) {
            OfficeXmlNode properties = paragraph.WChild("pPr");
            OfficeXmlNode pageBreak = properties.WChild("pageBreakBefore");
            if (pageBreak.IsNone) {
                pageBreak = WordRunFormatting.GetStyleChain(styles, properties.WChild("pStyle").WVal(), "paragraph")
                    .Select(style => style.WChild("pPr").WChild("pageBreakBefore")).FirstOrDefault(candidate => candidate.Exists);
            }
            if (pageBreak.IsNone) pageBreak = styles.WChild("docDefaults").WChild("pPrDefault").WChild("pPr").WChild("pageBreakBefore");
            return pageBreak.IsOn();
        }

        // The original paragraph stays before the fragment when surviving content precedes its first matched node.
        private static bool HasHtmlFragmentPrefix(HtmlFragmentTextSlice first) {
            if (first.Begin > 0) return true;
            for (OfficeXmlNode node = first.Node; node.Exists && !node.Is(W, "p"); node = node.Parent) {
                OfficeXmlNode preceding = node.PreviousSibling;
                if (preceding.Exists && !preceding.Is(W, "pPr") && !preceding.Is(W, "rPr")) return true;
            }
            return false;
        }

        private static NotSupportedException UnsupportedHtmlFragmentMatch() =>
            new NotSupportedException("The text match intersects content that cannot be split for a block-level fragment.");

        private static void ReplaceHtmlFragmentMatch(HtmlFragmentMatch match, OfficeXmlNode anchor, string? linkSplit,
            HashSet<string> changedLinkIds) {
            HtmlFragmentTextSlice first = match.Slices[0];
            OfficeXmlNode firstRun = first.Node.Parent;
            for (int index = 1; index < match.Slices.Count; index++) {
                HtmlFragmentTextSlice slice = match.Slices[index];
                OfficeXmlNode run = slice.Node.Parent;
                string text = WordParagraph.ReadVisibleText(slice.Node);
                if (slice.Begin == 0 && slice.End == text.Length) {
                    slice.Node.RemoveKeepingLeadingMarkup();
                    OfficeXmlNode parent = run.Parent;
                    RemoveEmptyRun(run);
                    if (parent.Is(W, "hyperlink") && parent.FirstChild.IsNone)
                        RemoveFragmentHyperlink(parent, changedLinkIds);
                } else {
                    SetFragmentText(slice.Node, text.Remove(slice.Begin, slice.End - slice.Begin));
                }
            }

            OfficeXmlNode paragraph = match.FirstParagraph.ParagraphNode;
            OfficeXmlNode suffixStart = SplitFragmentStartRun(firstRun, first, linkSplit, changedLinkIds);
            OfficeXmlNode properties = paragraph.WChild("pPr");
            OfficeXmlNode firstContent = properties.Exists ? properties.NextSibling : paragraph.FirstChild;
            if (suffixStart == firstContent || !HasParagraphContent(paragraph)) {
                paragraph.Parent.InsertBefore(anchor, paragraph);
                RemoveEmptyParagraph(paragraph);
            } else {
                paragraph.InsertAfterSelf(anchor);
                if (suffixStart.Exists || properties.WChild("sectPr").Exists) {
                    OfficeXmlNode suffix = CreateFragmentContinuation(match.FirstParagraph, match.HasPageBreakBefore);
                    MoveFragmentSiblings(suffixStart, suffix);
                    anchor.InsertAfterSelf(suffix);
                }
            }

            foreach (OfficeXmlNode following in match.FollowingParagraphs) RemoveEmptyParagraph(following);
        }

        private static OfficeXmlNode SplitFragmentStartRun(OfficeXmlNode run, HtmlFragmentTextSlice first,
            string? linkSplit, HashSet<string> changedLinkIds) {
            OfficeXmlNode followingChild = first.Node.NextSibling;
            string text = WordParagraph.ReadVisibleText(first.Node);
            string suffix = text.Substring(first.End);
            if (suffix.Length > 0 || followingChild.Exists) {
                OfficeXmlNode continuation = CloneFragmentShell(run, run.WChild("rPr"));
                if (suffix.Length > 0) {
                    OfficeXmlNode suffixText = first.Node.Clone();
                    SetFragmentText(suffixText, suffix);
                    continuation.Append(suffixText);
                }
                MoveFragmentSiblings(followingChild, continuation);
                run.InsertAfterSelf(continuation);
            }

            if (first.Begin > 0) SetFragmentText(first.Node, text.Substring(0, first.Begin));
            else first.Node.RemoveKeepingLeadingMarkup();

            OfficeXmlNode suffixStart = run.NextSibling;
            OfficeXmlNode parent = run.Parent;
            RemoveEmptyRun(run);
            if (!parent.Is(W, "hyperlink")) return suffixStart;

            // Each surviving external link needs its own relationship for later edits or removal.
            OfficeXmlNode afterLink = parent.NextSibling;
            if (suffixStart.Exists) {
                OfficeXmlNode rightLink = CloneFragmentShell(parent);
                MoveFragmentSiblings(suffixStart, rightLink);
                if (parent.FirstChild.Exists && linkSplit != null) rightLink.SetAttribute(R, "id", linkSplit);
                parent.InsertAfterSelf(rightLink);
                afterLink = rightLink;
            }
            if (parent.FirstChild.IsNone) RemoveFragmentHyperlink(parent, changedLinkIds);
            return afterLink;
        }

        private static OfficeXmlNode CloneFragmentShell(OfficeXmlNode node, OfficeXmlNode retainedChild = default) {
            OfficeXmlNode shell = node.Clone();
            foreach (OfficeXmlNode child in shell.Elements().ToArray()) child.Remove();
            if (retainedChild.Exists) shell.Append(retainedChild.Clone(preserveMarkup: true));
            return shell;
        }

        private static void RemoveFragmentHyperlink(OfficeXmlNode hyperlink, HashSet<string> changedLinkIds) {
            if (hyperlink.Attribute(R, "id") is string relationshipId) changedLinkIds.Add(relationshipId);
            hyperlink.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
        }

        private static OfficeXmlNode CreateFragmentContinuation(WordParagraph original, bool pageBreakBefore) {
            OfficeXmlNode paragraph = original.ParagraphNode;
            OfficeXmlNode result = paragraph.CreateElement(W, "p");
            OfficeXmlNode properties = paragraph.WChild("pPr");
            bool hasListMarker = WordListNumberingResolver.TryResolve(original, out var numbering);
            if (properties.IsNone && !hasListMarker && !pageBreakBefore) return result;
            OfficeXmlNode continuation = properties.Exists ? properties.Clone(preserveMarkup: true) : result.CreateElement(W, "pPr");
            OfficeXmlNode section = properties.WChild("sectPr");
            if (section.Exists) {
                OfficeXmlNode clone = continuation.WChild("sectPr");
                section.Remove();
                continuation.InsertBefore(section, clone);
                clone.Remove();
            }
            if (pageBreakBefore) {
                OfficeXmlNode pageBreak = ReplaceParagraphProperty(continuation, "pageBreakBefore");
                pageBreak.SetAttribute(W, "val", "false");
            }
            if (hasListMarker) {
                OfficeXmlNode number = ReplaceParagraphProperty(continuation, "numPr");
                number.Append(number.CreateElement(W, "numId")).SetAttribute(W, "val", "0");
                var definitions = WordListNumberingResolver.GetCachedStyleCatalog(original._document).ListDefinitions;
                if (definitions.TryGetValue(numbering.NumberId, out var definition) &&
                    definition.Levels.TryGetValue(numbering.Level, out var level) && level.SourceIndentation.Exists) {
                    OfficeXmlNode indentation = continuation.GetOrAddChild(W, "ind", WPPrView.Order);
                    MergeFragmentIndentation(level.SourceIndentation, indentation);
                }
            }
            result.Append(continuation);
            return result;
        }

        private static OfficeXmlNode ReplaceParagraphProperty(OfficeXmlNode properties, string localName) {
            OfficeXmlNode previous = properties.WChild(localName);
            if (previous.Exists) previous.RemoveKeepingLeadingMarkup();
            return properties.GetOrAddChild(W, localName, WPPrView.Order);
        }

        private static void MergeFragmentIndentation(OfficeXmlNode listIndentation, OfficeXmlNode directIndentation) {
            // Keep the list's text inset, leaving the marker's first-line position on the original paragraph.
            var directEdges = new HashSet<string>(directIndentation.Attributes().Select(attribute => Edge(attribute.LocalName)), StringComparer.Ordinal);
            foreach (OfficeXmlAttribute attribute in listIndentation.Attributes()) {
                string edge = Edge(attribute.LocalName);
                if (edge != "firstLine" && !directEdges.Contains(edge)) {
                    int ns = attribute.NamespaceUri switch {
                        "http://www.w3.org/XML/1998/namespace" => Xml,
                        "http://schemas.openxmlformats.org/wordprocessingml/2006/main" => W,
                        _ => OfficeXmlNamespaces.None
                    };
                    if (ns != OfficeXmlNamespaces.None || attribute.NamespaceUri.Length == 0)
                        directIndentation.SetAttribute(ns, attribute.LocalName, attribute.Value);
                }
            }

            static string Edge(string name) => name switch {
                "left" or "leftChars" or "start" or "startChars" => "start",
                "right" or "rightChars" or "end" or "endChars" => "end",
                "firstLine" or "firstLineChars" or "hanging" or "hangingChars" => "firstLine",
                _ => name
            };
        }

        private static void SetFragmentText(OfficeXmlNode node, string value) {
            node.SetInnerText(value);
            node.SetAttribute(Xml, "space", "preserve");
        }

        private static void MoveFragmentSiblings(OfficeXmlNode node, OfficeXmlNode destination) {
            while (node.Exists) {
                OfficeXmlNode next = node.NextSibling;
                if (node.Tree is { } tree && ReferenceEquals(tree, destination.Tree)) {
                    tree.MoveWithLeadingMarkup(node.Node, destination.Node);
                } else {
                    node.Remove();
                    destination.Append(node);
                }
                node = next;
            }
        }

        private static void RemoveEmptyRun(OfficeXmlNode run) {
            if (!run.Elements().Any(child => !child.Is(W, "rPr"))) run.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
        }

        private static bool HasParagraphContent(OfficeXmlNode paragraph) => paragraph.Elements().Any(child => !child.Is(W, "pPr"));

        private static void RemoveEmptyParagraph(OfficeXmlNode paragraph) {
            if (!HasParagraphContent(paragraph) && paragraph.WChild("pPr").WChild("sectPr").IsNone)
                paragraph.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
        }

        private sealed class HtmlFragmentMatch {
            internal HtmlFragmentMatch(WordParagraph firstParagraph, List<OfficeXmlNode> followingParagraphs, List<HtmlFragmentTextSlice> slices) {
                FirstParagraph = firstParagraph;
                FollowingParagraphs = followingParagraphs;
                Slices = slices;
            }

            internal bool HasPageBreakBefore { get; set; }
            internal WordParagraph FirstParagraph { get; }
            internal List<OfficeXmlNode> FollowingParagraphs { get; }
            internal List<HtmlFragmentTextSlice> Slices { get; }
        }

        private readonly struct HtmlFragmentTextSlice {
            internal HtmlFragmentTextSlice(OfficeXmlNode node, int begin, int end) {
                Node = node;
                Begin = begin;
                End = end;
            }

            internal OfficeXmlNode Node { get; }
            internal int Begin { get; }
            internal int End { get; }
        }
    }
}
