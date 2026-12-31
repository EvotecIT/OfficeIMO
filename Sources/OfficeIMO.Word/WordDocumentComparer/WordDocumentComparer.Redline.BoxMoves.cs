using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        // Block wrappers do not start a new story. Stop at a cell, box or
        // other structural boundary even when the body is also an ancestor.
        private static OfficeXmlNode BlockContainer(OfficeXmlNode block, bool throughWrappers = true) {
            var parent = block.Parent;
            if (!throughWrappers) return parent;
            while (parent.Is(W, "customXml") || parent.Is(W, "sdtContent") || parent.Is(W, "sdt")) parent = parent.Parent;
            return parent;
        }

        // Sibling-based placement must not move a paragraph mark or a table
        // across the boundary of its containing control.
        private static bool IsBodySibling(OfficeXmlNode block) =>
            BlockContainer(block, throughWrappers: false).Is(W, "body");

        private static IEnumerable<OfficeXmlNode> BlocksIn(OfficeXmlNode container, string name) =>
            container.DescendantElements(W, name).Where(block => BlockContainer(block) == container);

        // Only transfer a wrapper owned by this paragraph. A shared
        // wrapper can also contain blocks that remain in the edited body.
        private static OfficeXmlNode SingleBlockWrapper(OfficeXmlNode paragraph) {
            var content = paragraph.Parent;
            if (!content.Is(W, "sdtContent") && !content.Is(W, "customXml")) return default;
            if (content.Children().ToList().Any(child => child != paragraph && !child.Is(W, "customXmlPr"))) return default;
            return content.Is(W, "sdtContent") ? content.Parent : content;
        }

        // The insertion owns the whole drawing. Collect the source blocks before any
        // are restored, including the cell paragraphs that the text matcher skips.
        private sealed class BoxMoves {
            internal HashSet<OfficeXmlNode> Runs { get; } = new();
            internal HashSet<OfficeXmlNode> RestoredDrawings { get; } = new();
            // Source paragraphs restored whole, including pending cell copies.
            // The placement map alone only knows about copies already in the document.
            private readonly HashSet<OfficeXmlNode> _paragraphs = new();

            internal void IncludeDeletedParagraphs(IEnumerable<OfficeXmlNode> paragraphs) => _paragraphs.UnionWith(paragraphs);

            internal bool Restores(OfficeXmlNode node) {
                if (node.Is(W, "sdt") && Wrappers.Contains(node)) return true;
                for (; node.Exists; node = node.Parent) {
                    if (RestoredDrawings.Contains(node) || (node.Is(W, "p") && _paragraphs.Contains(node))) return true;
                }
                return false;
            }

            internal HashSet<OfficeXmlNode> Wrappers { get; } = new();
            internal HashSet<OfficeXmlNode> StandaloneHolders { get; } = new();

            // A table or a picture restored in its original cell has no body
            // paragraph mark to share with the drawing. Other content may still need it.
            internal void TrackStandaloneHolders(OfficeXmlNode body, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph,
                WordComparisonOptions options) {
                foreach (var holder in StandaloneHolders) {
                    if (holder.Child(W, "pPr").Child(W, "sectPr").Exists ||
                        !holder.Children().ToList().All(child => child.Is(W, "pPr") || child.Is(W, "ins") || IsEmptyRun(child)) ||
                        BlocksIn(body, "p").Any(p => targetForSourceParagraph(p) == holder)) continue;
                    if (holder.Child(W, "r").Exists) {
                        WrapUntrackedRuns(holder, "ins", options, options.RevisionDate ?? DateTimeOffset.UtcNow, run => run.Parent == holder);
                    }
                    TrackParagraphMark(holder, "ins", options);
                }

                static bool IsEmptyRun(OfficeXmlNode child) => child.Is(W, "r") &&
                    child.Children().ToList().All(node => node.Is(W, "rPr") || node.Is(W, "t") && node.InnerText.Length == 0);
            }

            internal HashSet<OfficeXmlNode> MovedTables { get; } = new();
            internal HashSet<OfficeXmlNode> BoxedTables { get; } = new();
            internal Dictionary<OfficeXmlNode, OfficeXmlNode> KeptCells { get; } = new();
            private readonly Dictionary<OfficeXmlNode, OfficeXmlNode> _survivors = new();
            /// <summary>The copy each removed table of the original has in the redline.</summary>
            internal Dictionary<OfficeXmlNode, OfficeXmlNode> RemovedTables { get; } = new();
            /// <summary>The body tables of the original that stay, with what they became.</summary>
            internal Dictionary<OfficeXmlNode, OfficeXmlNode> KeptTables { get; } = new();
            internal List<(OfficeXmlNode Source, Action Restore)> PendingPictures { get; } = new();

            // Work outwards from the original location. Never put a deleted
            // copy in a row or drawing that rejection will remove.
            internal OfficeXmlNode NearestContainer(OfficeXmlNode source, OfficeXmlNode body) {
                for (var node = source.Parent; node.Exists; node = node.Parent) {
                    if (!_survivors.TryGetValue(node, out var target) || !target.IsAttached || RestorationAnchor(target).IsNone) continue;
                    if (!node.Is(W, "tr")) return target;
                    // A deleted cell has no direct match. Prefer its nearest
                    // surviving sibling over a new cell at the same index.
                    var cells = RowCells(node);
                    int index = cells.FindIndex(cell => source.IsInside(cell));
                    foreach (var i in Enumerable.Range(0, cells.Count).OrderBy(i => Math.Abs(i - index))) {
                        if (_survivors.TryGetValue(cells[i], out var sibling) && sibling.IsAttached) return sibling;
                    }
                    var first = RowCells(target).FirstOrDefault();
                    if (first.Exists) return first;
                }
                return body;
            }

            internal List<MatchedIndexPair> TablePairs { get; } = new();
            internal Dictionary<string, string> Permissions { get; } = new(StringComparer.Ordinal);
            private readonly List<OfficeXmlNode> _originals = new();
            private readonly HashSet<OfficeXmlNode> _boxes = new();
            private HashSet<string> _bookmarks = new();
            private HashSet<string>? _comments;

            internal void Add(OfficeXmlNode original, OfficeXmlNode edited) {
                _originals.Add(original);
                _boxes.Add(AncestorW(edited, "txbxContent"));
                if (original.Is(W, "p")) _paragraphs.Add(original);
                else _paragraphs.UnionWith(original.DescendantElements(W, "p"));
            }

            internal void Prepare(IReadOnlyList<RedlineTableEntry> sources, IReadOnlyList<RedlineTableEntry> targets,
                WordComparisonResult result, WordComparisonOptions options, RedlineStories stories,
                Func<OfficeXmlNode, bool> sharesMark, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph,
                WordPackageView source, HashSet<OfficeXmlNode> ownRemovals, Dictionary<OfficeXmlNode, OfficeXmlNode> copies) {
                foreach (var target in targets) {
                    if (RestorationAnchor(target.Table).IsNone) BoxedTables.Add(target.Table);
                }
                if (RedlineStories.IncludesScope(options, WordComparisonScope.Table)) {
                    var rows = result.Findings.Where(finding => finding.Scope == WordComparisonScope.TableRow)
                        .ToLookup(finding => TryParseTableRowLocation(finding.Location, out int table, out _) ? table : -1);
                    var cells = result.Findings.Where(finding => finding.Scope == WordComparisonScope.TableCell)
                        .ToLookup(finding => TryParseTableCellLocation(finding.Location, out int table, out int row, out _)
                            ? (table, finding.DeletedCellTargetRow ?? row) : (-1, -1));
                    foreach (var pair in RedlinePairs(result, WordComparisonScope.Table, sources.Count, targets.Count)) {
                        var original = sources[pair.SourceIndex].Table;
                        var edited = targets[pair.TargetIndex].Table;
                        if (BoxedTables.Contains(edited) && sources[pair.SourceIndex].PartKey == BodyPartKey) {
                            // Only the outermost moved table needs a copy. Its
                            // nested rows come back with the enclosing cell.
                            if (MovedTables.Contains(AncestorW(original, "tbl"))) continue;
                            MovedTables.Add(original);
                            TablePairs.Add(pair);
                            Add(original, edited);
                        } else if (BoxedTables.Count != 0 && BlockContainer(original).Is(W, "body")) {
                            TablePairs.Add(pair);
                        }
                        // Nested tables have their own row findings and table index.
                        if (sources[pair.SourceIndex].PartKey == BodyPartKey && targets[pair.TargetIndex].PartKey == BodyPartKey &&
                            !HasAncestorW(edited, "txbxContent")) {
                            PairRetainedCells(original, edited, rows[pair.TargetIndex], row => cells[(pair.TargetIndex, row)]);
                        }
                    }
                }
                PreparePictureParagraphs(source, stories.Target, result, options, ownRemovals, copies, targetForSourceParagraph);
                if (_originals.Count == 0) return;
                // Either edited endpoint can be in an unmatched paragraph, even
                // outside a table. Search the complete target stories once.
                var boxes = _boxes.ToList();
                _bookmarks = PrepareBoxBookmarks(_originals, boxes, sharesMark);
                _comments = CommentStateFor(stories.Target.Main)?.PrepareBoxComments(_originals, boxes);
                stories.ReleaseBoxNotes(boxes);
                PreparePermissions(stories.Target.Main);
                RestoreOutsideMarkers(targetForSourceParagraph, options);
            }

            internal HashSet<OfficeXmlNode> PictureCells { get; } = new();

            // Picture-only lines have no paragraph finding. Restore their marks once,
            // unless some of the pictures still occupy the original paragraph.
            private void PreparePictureParagraphs(WordPackageView source, WordPackageView target, WordComparisonResult result,
                WordComparisonOptions options, HashSet<OfficeXmlNode> ownRemovals, Dictionary<OfficeXmlNode, OfficeXmlNode> copies,
                Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph) {
                var originals = GetRedlineImageEntries(source);
                if (originals.Count == 0) return;
                var edited = GetRedlineImageEntries(target, ownRemovals);
                var pairs = RedlinePairs(result, WordComparisonScope.Image, originals.Count, edited.Count);
                var cells = new HashSet<OfficeXmlNode>();
                var finalMarks = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
                foreach (var group in pairs.GroupBy(pair => AncestorW(originals[pair.SourceIndex].Run, "p"))) {
                    var paragraph = group.Key;
                    var container = BlockContainer(paragraph);
                    if (originals[group.First().SourceIndex].PartKey != BodyPartKey || Restores(paragraph) || copies.ContainsKey(paragraph) ||
                        (!container.Is(W, "body") && !container.Is(W, "tc")) || GetParagraphText(paragraph).Length != 0 ||
                        group.Any(pair => InsertedBoxHolder(edited[pair.TargetIndex].Run, Runs).IsNone)) continue;
                    var run = edited[group.First().TargetIndex].Run;
                    var holder = InsertedBoxHolder(run, Runs);
                    if (container.Is(W, "tc")) cells.Add(container);
                    else if (!HasFollowingParagraph(paragraph) && !HasFollowingParagraph(holder) && GetParagraphText(holder).Length == 0) {
                        finalMarks[paragraph] = holder;
                    }
                    Add(paragraph, run);
                    StandaloneHolders.Add(holder);
                    PendingPictures.Add((paragraph, () => {
                        var restored = Restore(paragraph, holder);
                        copies[paragraph] = restored;
                        TrackMarkers(restored, options);
                    }));
                }

                // When only picture paragraphs left the cell, the text rewrite
                // would manufacture a second set of empty paragraph marks.
                foreach (var cell in cells) {
                    if (!_survivors.TryGetValue(cell, out var retained)) continue;
                    var remaining = BlocksIn(cell, "p").Where(p => !Restores(p)).ToList();
                    var lines = BlocksIn(retained, "p").ToList();
                    if (remaining.Count == 0 && lines.Count == 1 && GetParagraphText(lines[0]).Length == 0 && !HasPictures(lines[0])) {
                        finalMarks[BlocksIn(cell, "p").Last()] = lines[0];
                    } else if (!remaining.Select(GetParagraphText).SequenceEqual(lines.Select(GetParagraphText))) continue;
                    PictureCells.Add(retained);
                }

                OfficeXmlNode Restore(OfficeXmlNode paragraph, OfficeXmlNode holder) {
                    // A final mark has no following paragraph to join. Keep
                    // it and record the original formatting on that mark.
                    if (finalMarks.TryGetValue(paragraph, out var last) && last.IsAttached && !copies.ContainsValue(last)) {
                        RestoreTextBoxAnchor(paragraph, last, options);
                        return last;
                    }
                    var destination = NearestContainer(paragraph, BodyOf(target.Main));
                    var copy = CreateDeletedParagraph(holder, paragraph, string.Empty, options);
                    CopyDeletedParagraphProperties(target, copy, paragraph);
                    var previous = Neighbour(paragraph.PreviousSibling);
                    var next = Neighbour(paragraph.NextSibling);
                    if (previous.Exists) return previous.InsertAfterSelf(copy);
                    if (next.Exists) return next.Parent.InsertBefore(copy, next);
                    if (destination.Is(W, "tc")) return destination.InsertBefore(copy, destination.Child(W, "p"));
                    if (destination.Is(W, "tbl")) return destination.InsertAfterSelf(copy);
                    return holder.Parent.InsertBefore(copy, holder);

                    OfficeXmlNode Neighbour(OfficeXmlNode sibling) {
                        if (!sibling.Is(W, "p")) return default;
                        var match = RestorationAnchor(targetForSourceParagraph(sibling));
                        return match.Exists && match.IsAttached && BlockContainer(match) == destination ? match : default;
                    }
                }
            }

            // The paragraph matcher excludes cells. Keep the corresponding
            // paragraph for range endpoints and pictures in unchanged cells.
            private void PairRetainedCells(OfficeXmlNode original, OfficeXmlNode edited, IEnumerable<WordComparisonFinding> rows,
                Func<int, IEnumerable<WordComparisonFinding>> cellChanges) {
                _survivors[original] = edited;
                var sourceRows = TableRows(original);
                var targetRows = TableRows(edited);
                foreach (var row in RedlinePairs(rows, sourceRows.Count, targetRows.Count)) {
                    _survivors[sourceRows[row.SourceIndex]] = targetRows[row.TargetIndex];
                    var cells = RowCells(sourceRows[row.SourceIndex]);
                    var retained = RowCells(targetRows[row.TargetIndex]);
                    foreach (var pair in RedlinePairs(cellChanges(row.TargetIndex), cells.Count, retained.Count)) {
                        var cell = cells[pair.SourceIndex];
                        var target = retained[pair.TargetIndex];
                        _survivors[cell] = target;
                        var paragraphs = BlocksIn(cell, "p").ToList();
                        if (!paragraphs.Any(p => HasPictures(p) || p.Children().ToList().Any(node =>
                            IsPermission(node) || IsCommentMarker(node) || node.Is(W, "bookmarkStart") || node.Is(W, "bookmarkEnd")))) continue;
                        var targets = BlocksIn(target, "p").ToList();
                        foreach (var match in FindMatchingIndexes(paragraphs.Select(GetParagraphText).ToList(),
                            targets.Select(GetParagraphText).ToList(), StringComparer.Ordinal)) {
                            KeptCells[paragraphs[match.SourceIndex]] = targets[match.TargetIndex];
                        }
                    }
                }
            }

            private void PreparePermissions(WordPartView? target) {
                var markers = BoxMarkers(_originals, "permStart", "permEnd");
                if (markers.Count == 0 || target == null) return;
                int next = 0;
                foreach (var marker in target.Root.DescendantElements(W, "permStart")) {
                    if (int.TryParse(marker.Attribute(W, "id"), out int id) && id >= next) next = id + 1;
                }
                foreach (var marker in markers) {
                    if (marker.Attribute(W, "id") is { } id && !Permissions.ContainsKey(id)) {
                        Permissions[id] = (next++).ToString(System.Globalization.CultureInfo.InvariantCulture);
                    }
                }
            }

            // The other end can be in a retained paragraph. It belongs to the
            // rejected range only, just like the markers in the restored copy.
            private void RestoreOutsideMarkers(Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph, WordComparisonOptions options) {
                if ((_comments == null || _comments.Count == 0) && Permissions.Count == 0) return;
                foreach (var paragraph in BlocksIn(BlockContainer(_originals[0]), "p").ToList().Concat(KeptCells.Keys)) {
                    if (Restores(paragraph)) continue;
                    var target = targetForSourceParagraph(paragraph);
                    if (!target.Exists) continue;
                    if (_comments?.Count > 0 && HasCommentMarkers(paragraph)) CarryParagraphComments(paragraph, target);
                    foreach (var marker in paragraph.Children().ToList()) {
                        if (!IsPermission(marker) || marker.Attribute(W, "id") is not { } id ||
                            !Permissions.TryGetValue(id, out var mapped)) continue;
                        var copy = ImportWordDiffElement(target, marker);
                        copy.SetAttribute(W, "id", mapped);
                        if (marker.Is(W, "permStart")) target.InsertBefore(copy, target.Children().ToList().FirstOrDefault(n => !n.Is(W, "pPr")));
                        else target.Append(copy);
                    }
                    TrackMarkers(target, options);
                }
            }

            internal void TrackMarkers(OfficeXmlNode paragraph, WordComparisonOptions options) =>
                TrackRestoredBoxMarkers(paragraph, _bookmarks, _comments, Permissions, options);
        }

        private static bool IsPermission(OfficeXmlNode marker) => marker.Is(W, "permStart") || marker.Is(W, "permEnd");
    }
}
