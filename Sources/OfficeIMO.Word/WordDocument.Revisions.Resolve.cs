using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    // Accepting or rejecting one tracked change, by where it sits (ECMA-376 Part 1, 17.13.5).
    public partial class WordDocument {

        /// <summary>
        /// A tracked change this document can accept or reject: the revisions <see cref="TryGetRevisionType"/> reports,
        /// table cell insertions, deletions and merges, numbering changes, custom XML markup changes and move ranges.
        /// </summary>
        private static bool TryGetResolvableRevision(OfficeXmlNode element, out WordReviewRevisionType type) {
            if (TryGetWordRevision(element, out type)) return true;
            if (element.NamespaceId != W || !element.IsModelElement()) return false;
            switch (element.LocalName) {
                case "cellIns":
                case "customXmlInsRangeStart":
                    type = WordReviewRevisionType.Insertion;
                    return true;
                case "cellDel":
                case "customXmlDelRangeStart":
                    type = WordReviewRevisionType.Deletion;
                    return true;
                case "moveFromRangeStart":
                case "customXmlMoveFromRangeStart":
                    type = WordReviewRevisionType.MoveFrom;
                    return true;
                case "moveToRangeStart":
                case "customXmlMoveToRangeStart":
                    type = WordReviewRevisionType.MoveTo;
                    return true;
                case "cellMerge":
                    type = WordReviewRevisionType.TableCellFormatting;
                    return true;
                case "numberingChange":
                    type = WordReviewRevisionType.ParagraphFormatting;
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>The runs that start a field in the paragraphs <paramref name="matches"/> are in, inner fields first.</summary>
        private static List<OfficeXmlNode> FieldsBesideRevisions(List<RevisionCandidate> matches) {
            var paragraphs = new HashSet<OfficeXmlNode>();
            var fields = new List<OfficeXmlNode>();
            foreach (RevisionCandidate match in matches) {
                OfficeXmlNode paragraph = match.Element.Parent;
                while (paragraph.Exists && !paragraph.Is(W, "p")) paragraph = paragraph.Parent;
                if (!paragraph.Exists || !paragraphs.Add(paragraph)) continue;
                fields.AddRange(paragraph.DescendantElements(excludeUnknownContent: true)
                    .Where(node => node.Is(W, "r") && WordHyperlinkField.StartsField(node)));
            }
            fields.Reverse();
            return fields;
        }

        /// <summary>
        /// Turns changed links back into hyperlinks once no tracked change is left in them, as Word does: while one is, a
        /// changed link is stored as a HYPERLINK field.
        /// </summary>
        private static void RestoreLinks(List<OfficeXmlNode> fields) {
            var parts = new Dictionary<OfficeXmlTree, WordPartView?>();
            foreach (OfficeXmlNode field in fields) {
                if (!field.IsAttached || field.Tree is not { } tree) continue;
                if (!parts.TryGetValue(tree, out WordPartView? part)) parts[tree] = part = WordPackageView.OwnedPartContaining(field);
                if (part != null) WordHyperlinkField.Restore(field, part);
            }
        }

        private static bool IsRevisionRangeMarker(OfficeXmlNode element) => element.LocalName is "moveFromRangeStart" or "moveToRangeStart";

        private static bool IsPropertyChange(OfficeXmlNode element) =>
            element.NamespaceId == W && element.LocalName is "rPrChange" or "pPrChange" or "sectPrChange" or "tblPrChange"
                or "tblPrExChange" or "tblGridChange" or "trPrChange" or "tcPrChange";

        private static bool IsInsidePropertyChange(OfficeXmlNode element, OfficeXmlNode story) {
            for (OfficeXmlNode ancestor = element.Parent; ancestor.Exists && ancestor != story; ancestor = ancestor.Parent) {
                if (IsPropertyChange(ancestor)) return true;
            }
            return false;
        }

        private static void ApplyRevisionOperation(WordRevisionOperationKind operation, RevisionCandidate candidate, WordRevisionFilter filter, List<OfficeXmlNode> paragraphJoins) {
            OfficeXmlNode element = candidate.Element;
            bool accept = operation == WordRevisionOperationKind.Accept;
            if (ResolveMarker(element, accept, candidate.Story, paragraphJoins)) return;

            switch (candidate.RevisionType) {
                case WordReviewRevisionType.Insertion:
                case WordReviewRevisionType.MoveTo:
                    if (accept) PromoteRevisionRuns(candidate, restoreDeletedText: false, operation, filter, paragraphJoins);
                    else element.RemoveKeepingLeadingMarkup();
                    break;
                case WordReviewRevisionType.Deletion:
                case WordReviewRevisionType.MoveFrom:
                    if (accept) {
                        // A shared text box holder survives acceptance. Remove the
                        // empty link left beside it when all linked content moved.
                        var parent = element.Parent;
                        element.RemoveKeepingLeadingMarkup();
                        if (parent.Is(W, "hyperlink") && parent.FirstChild.IsNone && parent.Parent.Is(W, "p") &&
                            parent.Parent.DescendantElements(W, "txbxContent").Any()) parent.RemoveKeepingLeadingMarkup();
                    } else PromoteRevisionRuns(candidate, restoreDeletedText: true, operation, filter, paragraphJoins);
                    break;
                default:
                    ResolvePropertyChange(element, accept);
                    break;
            }
        }

        /// <summary>
        /// Resolves a change that marks something other than run content: a paragraph mark, a table row or cell, a
        /// numbering reference, a custom XML element or a move range. Returns false for content revisions and property
        /// changes, which the caller handles.
        /// </summary>
        private static bool ResolveMarker(OfficeXmlNode element, bool accept, OfficeXmlNode story, List<OfficeXmlNode> paragraphJoins) {
            string name = element.LocalName;
            bool inserted = name is "ins" or "moveTo";
            bool deleted = name is "del" or "moveFrom";
            OfficeXmlNode parent = element.Parent;
            if (inserted || deleted) {
                // Content wins: the mark goes, and the marked item goes too when the change removes it.
                bool removesItem = inserted ? !accept : accept;
                if (parent.Is(W, "rPr") && parent.Parent.Is(W, "pPr") && parent.Parent.Parent.Is(W, "p")) {
                    OfficeXmlNode paragraph = parent.Parent.Parent;
                    element.RemoveKeepingLeadingMarkup();
                    // Joined once every other change is resolved, when what is left of the paragraph is known.
                    if (removesItem) paragraphJoins.Add(paragraph);
                    return true;
                }
                if (parent.Is(W, "trPr")) {
                    OfficeXmlNode row = parent.Parent;
                    element.RemoveKeepingLeadingMarkup();
                    if (removesItem && row.Is(W, "tr")) RemoveTableRow(row);
                    return true;
                }
                if (parent.Is(W, "numPr")) {
                    if (removesItem) parent.RemoveKeepingLeadingMarkup();
                    else element.RemoveKeepingLeadingMarkup();
                    return true;
                }
                if (parent.Is(W, "rPr")) {
                    // A mark in other run properties has no content of its own to keep or remove.
                    element.RemoveKeepingLeadingMarkup();
                    return true;
                }
                return false;
            }

            switch (name) {
                case "cellIns":
                case "cellDel": {
                    OfficeXmlNode cell = parent.Parent;
                    element.RemoveKeepingLeadingMarkup();
                    if ((name == "cellIns" ? !accept : accept) && cell.Is(W, "tc")) RemoveTableCell(cell);
                    return true;
                }
                case "cellMerge":
                    // The change records the vertical merge before (vMergeOrig) and after (vMerge) it.
                    ApplyVerticalMerge(parent, element.Attribute(W, accept ? "vMerge" : "vMergeOrig"));
                    element.RemoveKeepingLeadingMarkup();
                    return true;
                case "numberingChange":
                    element.RemoveKeepingLeadingMarkup();
                    return true;
                case "moveFromRangeStart":
                case "moveToRangeStart":
                    RemoveRangeEnd(element, story, name.Replace("Start", "End"));
                    element.RemoveKeepingLeadingMarkup();
                    return true;
                case "customXmlInsRangeStart":
                case "customXmlDelRangeStart":
                case "customXmlMoveFromRangeStart":
                case "customXmlMoveToRangeStart": {
                    bool markupInserted = name is "customXmlInsRangeStart" or "customXmlMoveToRangeStart";
                    // Bookmarks, comment ranges and similar markers may sit between the range start and the wrapper.
                    OfficeXmlNode marked = element.NextSibling;
                    while (IsParagraphNeighborMarker(marked)) marked = marked.NextSibling;
                    RemoveRangeEnd(element, story, name.Replace("Start", "End"));
                    element.RemoveKeepingLeadingMarkup();
                    if (markupInserted ? !accept : accept) UnwrapCustomMarkup(marked);
                    return true;
                }
                default:
                    return false;
            }
        }

        private static void RemoveRangeEnd(OfficeXmlNode start, OfficeXmlNode story, string endName) {
            string? id = start.Attribute(W, "id");
            if (id == null) return;
            foreach (OfficeXmlNode end in story.DescendantElements(excludeUnknownContent: true)) {
                if (end.Is(W, endName) && end.Attribute(W, "id") == id) {
                    end.RemoveKeepingLeadingMarkup();
                    return;
                }
            }
        }

        /// <summary>Removes the custom XML or content control element a markup change added, keeping its content.</summary>
        private static void UnwrapCustomMarkup(OfficeXmlNode marked) {
            if (marked.IsNone || marked.NamespaceId != W) return;
            OfficeXmlNode content = marked.LocalName switch {
                "sdt" => marked.Child(W, "sdtContent"),
                "customXml" or "smartTag" => marked,
                _ => default
            };
            if (content.IsNone) return;
            OfficeXmlNode parent = marked.Parent;
            foreach (OfficeXmlNode child in content.Elements().ToArray()) {
                if (child.Is(W, "customXmlPr") || child.Is(W, "smartTagPr")) continue;
                MoveReviewNode(child, parent, marked);
            }
            marked.RemoveKeepingLeadingMarkup();
        }

        private static readonly HashSet<string> ParagraphNeighborMarkers = new(StringComparer.Ordinal) {
            "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "permStart", "permEnd", "proofErr",
            "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
            "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd",
            "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd", "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd"
        };

        /// <summary>True for a bookmark, comment range or similar marker that can sit between two paragraphs without content of its own.</summary>
        internal static bool IsParagraphNeighborMarker(OfficeXmlNode element) =>
            element.Exists && element.NamespaceId == W && ParagraphNeighborMarkers.Contains(element.LocalName);

        /// <summary>
        /// Joins a paragraph whose mark was removed with the paragraph after it, as Word does: what is left of its content
        /// moves to the start of the next paragraph. The properties belong to the mark that is left, so the joined paragraph
        /// has the next paragraph's, and a formatting change pending on the removed mark goes with it. A section break on the removed mark goes with it, joining its
        /// section to the next one. A paragraph with no paragraph after it in the same container keeps its mark.
        /// </summary>
        private static void RemoveParagraphMark(OfficeXmlNode paragraph) {
            OfficeXmlNode properties = paragraph.Child(W, "pPr");
            // The section break goes with the mark, as in Word: the section's content joins the section after it.
            properties.RemoveChildren(W, "sectPr", keepLeadingMarkup: true);
            OfficeXmlNode next = paragraph.NextSibling;
            while (IsParagraphNeighborMarker(next)) next = next.NextSibling;
            if (!next.Is(W, "p")) {
                // A mark before a table or content control has no paragraph to join: an empty paragraph goes, as in
                // Word, keeping its markers in place; one with content keeps its mark.
                // Rejecting the text of a link can leave an empty hyperlink before a restored table.
                bool EmptyLink(OfficeXmlNode child) => next.Is(W, "tbl") && child.Is(W, "hyperlink") && child.FirstChild.IsNone;
                if (next.Exists && next.NamespaceId == W && next.LocalName is "tbl" or "sdt" && !HasVisibleRunContent(paragraph) &&
                    paragraph.Elements().All(child => child.Is(W, "pPr") || EmptyLink(child) || IsParagraphNeighborMarker(child))) {
                    foreach (OfficeXmlNode child in paragraph.Elements().ToArray()) {
                        if (!child.Is(W, "pPr") && !EmptyLink(child)) MoveReviewNode(child, paragraph.Parent, paragraph);
                    }
                    paragraph.RemoveKeepingLeadingMarkup();
                }
                return;
            }

            OfficeXmlNode before = next.FirstChild;
            while (before.Exists && before.Is(W, "pPr")) before = before.NextSibling;
            var markers = new List<OfficeXmlNode>();
            for (OfficeXmlNode marker = paragraph.NextSibling; marker.Exists && marker != next; marker = marker.NextSibling) markers.Add(marker);
            foreach (OfficeXmlNode child in paragraph.Elements().ToArray()) {
                if (child.Is(W, "pPr")) continue;
                MoveReviewNode(child, next, before);
            }
            // Markers between the two paragraphs go where the two contents meet, so bookmark and comment ranges keep
            // their order.
            foreach (OfficeXmlNode marker in markers) MoveReviewNode(marker, next, before);
            paragraph.RemoveKeepingLeadingMarkup();
        }

        /// <summary>Sets a cell's vertical merge from a <c>w:cellMerge</c> value: <c>rest</c> starts a merge, <c>cont</c> continues one, none leaves the cell unmerged.</summary>
        private static void ApplyVerticalMerge(OfficeXmlNode cellProperties, string? value) {
            if (!cellProperties.Is(W, "tcPr")) return;
            cellProperties.RemoveChildren(W, "vMerge", keepLeadingMarkup: true);
            // "rest" is a split cell, the same as no setting; "cont" continues the merge from the cell above.
            if (value != "cont") return;
            cellProperties.InsertOrdered(cellProperties.CreateElement(W, "vMerge"), WTcPrView.Order);
        }

        private static bool HasVisibleRunContent(OfficeXmlNode paragraph) {
            // Only the branch of each mc:AlternateContent that Word renders counts. An equation's runs are m:r, so it
            // counts as content on its own.
            foreach (OfficeXmlNode node in WordStoryContent.Descendants(paragraph)) {
                if (node.Is(OfficeXmlNamespaces.Math, "oMath")) return true;
                if (!node.Is(W, "r")) continue;
                for (OfficeXmlNode child = node.FirstChild; child.Exists; child = child.NextSibling) {
                    if (!child.Is(W, "rPr")) return true;
                }
            }
            return false;
        }

        private static void RemoveTableRow(OfficeXmlNode row) {
            OfficeXmlNode table = row.Parent;
            while (table.Is(W, "customXml") || table.Is(W, "sdtContent") || table.Is(W, "sdt")) table = table.Parent;
            row.RemoveKeepingLeadingMarkup();
            if (table.Is(W, "tbl") && table.Child(W, "tr").IsNone && !table.Descendants(W, "tr").Any()) RemoveTable(table);
        }

        // Rows of a split table share a revision save id that starts like this. Word's own ids start with zeros.
        private const string SplitTableMark = "7FD";

        /// <summary>A new mark for the rows of one table that a compare splits.</summary>
        internal static string CreateSplitTableMark() => SplitTableMark + WordHeadersAndFooters.GenerateRsid().Substring(SplitTableMark.Length);

        private static string? SplitMarkOf(OfficeXmlNode table, bool last) {
            List<OfficeXmlNode> rows = table.Children(W, "tr").ToList();
            string? mark = rows.Count == 0 ? null : rows[last ? rows.Count - 1 : 0].Attribute(W, "rsidTr");
            return mark?.StartsWith(SplitTableMark, StringComparison.Ordinal) == true ? mark : null;
        }

        /// <summary>The pieces of split tables that a change is about, with the pieces beside them, in document order.</summary>
        private static List<OfficeXmlNode> SplitTablesAround(List<RevisionCandidate> matches) {
            HashSet<OfficeXmlNode> visited = new(), seen = new();
            var tables = new List<OfficeXmlNode>();
            foreach (RevisionCandidate match in matches) {
                OfficeXmlNode parent = match.Element.Parent;
                OfficeXmlNode table = parent.Is(W, "tblPr") || parent.Is(W, "tblGrid") ? parent.Parent : parent.Is(W, "trPr") ? parent.Parent.Parent : default;
                if (!table.Is(W, "tbl") || !visited.Add(table) || SplitMarkOf(table, false) == null) continue;
                foreach (OfficeXmlNode piece in new[] { table.PreviousSibling, table, table.NextSibling }) {
                    if (piece.Is(W, "tbl") && SplitMarkOf(piece, false) != null && seen.Add(piece)) tables.Add(piece);
                }
            }
            return tables;
        }

        /// <summary>
        /// Joins the pieces of a table that a compare split: it writes removed rows as a table of their own beside the kept rows
        /// when the table's settings changed. Pieces that follow each other with the same settings are one table again. Other tables
        /// that follow each other stay apart.
        /// </summary>
        private static void JoinSplitTables(List<OfficeXmlNode> tables) {
            for (int index = tables.Count - 1; index >= 0; index--) {
                OfficeXmlNode table = tables[index], previous = table.PreviousSibling;
                if (!table.Parent.Exists || !previous.Is(W, "tbl") || SplitMarkOf(table, false) is not { } mark || SplitMarkOf(previous, true) != mark ||
                    !HasSameMarkup(previous.Child(W, "tblPr"), table.Child(W, "tblPr")) || !HasSameMarkup(previous.Child(W, "tblGrid"), table.Child(W, "tblGrid"))) continue;
                foreach (OfficeXmlNode child in table.Children().ToList()) {
                    if (!child.Is(W, "tblPr") && !child.Is(W, "tblGrid")) previous.Tree!.MoveWithLeadingMarkup(child.Node, previous.Node);
                }
                table.Remove();
            }

            static bool HasSameMarkup(OfficeXmlNode first, OfficeXmlNode second) {
                if (!first.Exists || !second.Exists) return first.Exists == second.Exists;
                if (first.NamespaceUri != second.NamespaceUri || first.LocalName != second.LocalName || !Attributes(first).SequenceEqual(Attributes(second))) return false;
                List<OfficeXmlNode> firstChildren = first.Elements().ToList(), secondChildren = second.Elements().ToList();
                return firstChildren.Count == secondChildren.Count && firstChildren.Zip(secondChildren, HasSameMarkup).All(same => same);
            }

            static IEnumerable<string> Attributes(OfficeXmlNode node) => node.Attributes()
                .Where(attribute => attribute.NamespaceUri != "http://www.w3.org/2000/xmlns/" && !attribute.LocalName.StartsWith("rsid", StringComparison.Ordinal))
                .Select(attribute => attribute.NamespaceUri + ":" + attribute.LocalName + "=" + attribute.Value).OrderBy(value => value, StringComparer.Ordinal);
        }

        private static void RemoveTableCell(OfficeXmlNode cell) {
            OfficeXmlNode row = cell.Parent;
            cell.RemoveKeepingLeadingMarkup();
            if (row.Is(W, "tr") && row.Child(W, "tc").IsNone && !row.Descendants(W, "tc").Any()) RemoveTableRow(row);
        }

        private static void RemoveTable(OfficeXmlNode table) {
            OfficeXmlNode container = table.Parent;
            table.RemoveKeepingLeadingMarkup();
            // A cell must still end with a paragraph.
            if (container.Is(W, "tc") && container.Child(W, "p").IsNone) container.Append(container.CreateElement(W, "p"));
        }

        /// <summary>
        /// Accepting a property change keeps the current properties; rejecting it puts back the ones stored in the change.
        /// The stored properties hold only what the change covers, so what sits beside them in the container (a paragraph
        /// mark's run properties and revisions, a section's header and footer references, a row's insertion mark) stays.
        /// </summary>
        private static void ResolvePropertyChange(OfficeXmlNode change, bool accept) {
            if (accept || !IsPropertyChange(change)) {
                change.RemoveKeepingLeadingMarkup();
                return;
            }

            OfficeXmlNode container = change.Parent;
            if (container.IsNone) return;
            HashSet<string> kept = KeptBesidePropertyChange(change);
            foreach (OfficeXmlNode child in container.Elements().ToArray()) {
                if (child != change && !IsKept(child)) child.RemoveKeepingLeadingMarkup();
            }

            // Section header and footer references come first in a section; everything else kept trails the properties.
            OfficeXmlNode anchor = change.LocalName == "sectPrChange" ? change : container.FirstChild;
            OfficeXmlNode stored = change.FirstChild;
            if (stored.Exists) {
                foreach (OfficeXmlNode child in stored.Elements().ToArray()) {
                    if (IsKept(child)) child.RemoveKeepingLeadingMarkup();
                }
                // Lifting the stored element keeps the comments and processing instructions a producer left in it.
                MoveReviewNode(stored, container, anchor);
                LiftRevision(stored, restoreDeletedText: false);
            }
            change.RemoveKeepingLeadingMarkup();

            bool IsKept(OfficeXmlNode child) => child.NamespaceId == W && kept.Contains(child.LocalName);
        }

        private static readonly HashSet<string> NoKeptProperties = new(StringComparer.Ordinal);
        private static readonly HashSet<string> ParagraphKeptProperties = new(StringComparer.Ordinal) { "rPr", "sectPr", "pPrChange" };
        private static readonly HashSet<string> ParagraphMarkKeptProperties = new(StringComparer.Ordinal) { "ins", "del", "moveFrom", "moveTo", "rPrChange" };
        private static readonly HashSet<string> RowKeptProperties = new(StringComparer.Ordinal) { "ins", "del", "trPrChange" };
        private static readonly HashSet<string> CellKeptProperties = new(StringComparer.Ordinal) { "cellIns", "cellDel", "cellMerge", "tcPrChange" };
        private static readonly HashSet<string> SectionKeptProperties = new(StringComparer.Ordinal) { "headerReference", "footerReference", "sectPrChange" };

        private static HashSet<string> KeptBesidePropertyChange(OfficeXmlNode change) => change.LocalName switch {
            "pPrChange" => ParagraphKeptProperties,
            "rPrChange" when change.Parent.Parent.Is(W, "pPr") => ParagraphMarkKeptProperties,
            "trPrChange" => RowKeptProperties,
            "tcPrChange" => CellKeptProperties,
            "sectPrChange" => SectionKeptProperties,
            _ => NoKeptProperties
        };

        private static void PromoteRevisionRuns(RevisionCandidate candidate, bool restoreDeletedText,
            WordRevisionOperationKind operation, WordRevisionFilter filter, List<OfficeXmlNode> paragraphJoins) {
            OfficeXmlNode[] children = candidate.Element.Elements().ToArray();
            LiftRevision(candidate.Element, restoreDeletedText: false);
            foreach (OfficeXmlNode promoted in children) {
                if (restoreDeletedText) RestoreDeletedTextInRuns(promoted);

                // Finish matching nested revisions from the inside out. The original handles stay attached as their
                // parents are lifted, so the document-level scan can ignore matches that have already been finalized.
                foreach (OfficeXmlNode nested in promoted.DescendantElements(excludeUnknownContent: true).Reverse().ToArray()) {
                    FinalizeIfMatching(nested);
                }
                FinalizeIfMatching(promoted);
            }

            void FinalizeIfMatching(OfficeXmlNode element) {
                if (!element.IsInside(candidate.Story) || !TryGetResolvableRevision(element, out WordReviewRevisionType type) ||
                    IsInsidePropertyChange(element, candidate.Story)) return;
                var nested = new RevisionCandidate(element, type, candidate.LocationKind, candidate.PartUri, candidate.Story);
                if (MatchesFilter(nested, filter)) FinalizeNestedRevision(nested, operation, paragraphJoins);
            }
        }

        private static void FinalizeNestedRevision(RevisionCandidate revision, WordRevisionOperationKind operation, List<OfficeXmlNode> paragraphJoins) {
            bool accept = operation == WordRevisionOperationKind.Accept;
            if (ResolveMarker(revision.Element, accept, revision.Story, paragraphJoins)) return;
            switch (revision.RevisionType) {
                case WordReviewRevisionType.Insertion:
                case WordReviewRevisionType.MoveTo:
                    if (accept) LiftRevision(revision.Element, restoreDeletedText: false);
                    else revision.Element.RemoveKeepingLeadingMarkup();
                    break;
                case WordReviewRevisionType.Deletion:
                case WordReviewRevisionType.MoveFrom:
                    if (accept) revision.Element.RemoveKeepingLeadingMarkup();
                    else LiftRevision(revision.Element, restoreDeletedText: true);
                    break;
                default:
                    ResolvePropertyChange(revision.Element, accept);
                    break;
            }
        }

        private static void RestoreDeletedTextInRuns(OfficeXmlNode element) {
            if (element.Is(W, "r")) RestoreDeletedText(element);
            foreach (OfficeXmlNode run in element.DescendantElements(excludeUnknownContent: true).Where(node => node.Is(W, "r")).ToArray()) {
                RestoreDeletedText(run);
            }
        }

        /// <summary>Turns deleted text and deleted field instructions back into their live forms.</summary>
        private static void RestoreDeletedText(OfficeXmlNode run) {
            foreach (OfficeXmlNode deleted in run.DescendantElements(excludeUnknownContent: true)
                         .Where(node => node.Is(W, "delText") || node.Is(W, "delInstrText")).ToArray()) {
                OfficeXmlNode restored = deleted.Parent.CreateElement(W, deleted.LocalName == "delText" ? "t" : "instrText");
                restored.SetInnerText(deleted.InnerText);
                if (deleted.Attribute(Xml, "space") is { } space) restored.SetAttribute(Xml, "space", space);
                deleted.InsertAfterSelf(restored);
                deleted.RemoveKeepingLeadingMarkup();
            }
        }

        private static void LiftRevision(OfficeXmlNode revision, bool restoreDeletedText) {
            if (restoreDeletedText) RestoreDeletedTextInRuns(revision);
            revision.Tree?.UnwrapElement(revision.Node);
        }
    }
}
