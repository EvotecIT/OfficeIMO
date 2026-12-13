using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private sealed partial class RedlineStories {
            private readonly Dictionary<OfficeXmlNode, (OfficeXmlNode Source, OfficeXmlNode Edited)> _mixedCells = new();
            private readonly Dictionary<OfficeXmlNode, OfficeXmlNode> _sourceCells = new();
            internal HashSet<OfficeXmlNode> RevisedControls { get; } = new();

            internal OfficeXmlNode SourceCell(OfficeXmlNode target) =>
                _mixedCells.TryGetValue(target, out var cells) ? cells.Source : default;

            internal OfficeXmlNode TargetCell(OfficeXmlNode node) =>
                _sourceCells.TryGetValue(AncestorW(node, "tc"), out var cell) && cell.IsAttached ? cell : default;
            internal bool OwnsCell(OfficeXmlNode cell) => _mixedCells.ContainsKey(cell);

            internal bool ControlRevised(OfficeXmlNode paragraph) =>
                RevisedControls.Count != 0 && RevisedControls.Contains(AncestorW(paragraph, "sdt"));

            // Keep the untouched target before any pass can edit a control, picture or nested table.
            internal void PrepareMixedCells(WordComparisonResult result, ref List<RedlineTableEntry>? sources, ref List<RedlineTableEntry>? targets) {
                if (!_options.TrackTextFindings || !_options.TrackFeatureFindings) return;
                foreach (var finding in result.Findings) {
                    if (!finding.MixedCell || !ShouldTrackFinding(finding, _options) ||
                        finding.ModifiedCellSourceRow is not int row || finding.SourceIndex is not int column ||
                        !TryParseTableCellLocation(finding.Location, out int table, out int targetRow, out int targetColumn) ||
                        !result.ModifiedTableSources.TryGetValue(table, out int sourceTable)) continue;
                    sources ??= GetRedlineTableEntries(_source);
                    targets ??= GetRedlineTableEntries(_target);
                    var original = Cell(sources, sourceTable, row, column);
                    var edited = Cell(targets, table, targetRow, targetColumn);
                    if (original.Exists && edited.Exists) {
                        _mixedCells[edited] = (original, edited.Clone(preserveMarkup: true));
                        _sourceCells[original] = edited;
                    }
                }

                static OfficeXmlNode Cell(List<RedlineTableEntry> tables, int index, int row, int column) {
                    if (index < 0 || index >= tables.Count) return default;
                    var line = TableRows(tables[index].Table).ElementAtOrDefault(row);
                    return line.Exists ? RowCells(line).ElementAtOrDefault(column) : default;
                }
            }

            internal void VerifyMixedCells() {
                // Resolve inner cells first. The enclosing cell sees the final nested table.
                foreach (var pair in _mixedCells.OrderByDescending(item => Depth(item.Key))) {
                    var cell = pair.Key;
                    if (!cell.IsAttached || Boxes.BoxedTables.Contains(AncestorW(cell, "tbl"))) continue;
                    var (source, edited) = pair.Value;
                    var part = WordPackageView.OwnedPartContaining(cell);
                    if (part == null) continue;
                    if (Content(edited).SequenceEqual(Content(WordDocument.ResolveCellCopy(cell, WordRevisionOperationKind.Accept))) &&
                        Content(source).SequenceEqual(Content(WordDocument.ResolveCellCopy(cell, WordRevisionOperationKind.Reject)))) continue;
                    // Use the story writers for both halves, including their relationships and row marks.
                    foreach (var child in cell.Children().ToList()) if (!child.Is(W, "tcPr")) child.Remove();
                    AppendDeletedStoryContent(cell, source);
                    foreach (var control in Wrappers(cell)) TrackDeletedMarkup(control, _options);
                    var inserted = cell.Children().ToList().Count;
                    AppendInsertedStoryContent(cell, edited, part, part);
                    foreach (var block in cell.Children().ToList().Skip(inserted)) {
                        if (block.Is(W, "sdt") || block.Is(W, "customXml")) TrackMarkup(block, "customXmlInsRange", _options);
                        foreach (var control in Wrappers(block)) TrackMarkup(control, "customXmlInsRange", _options);
                    }
                    EnsureCellHasParagraph(cell);
                }

                static int Depth(OfficeXmlNode cell) {
                    int depth = 0;
                    for (var node = cell.Parent; node.Exists; node = node.Parent) depth++;
                    return depth;
                }

                static List<OfficeXmlNode> Wrappers(OfficeXmlNode cell) => EnumerateComparableDescendants(cell)
                    .Where(n => n.Is(W, "sdt") || n.Is(W, "customXml")).ToList();
            }

            // Compare selected markup in document order, independent of run boundaries,
            // revision IDs and the relationship IDs assigned to copied pictures.
            private static IEnumerable<string> Content(OfficeXmlNode cell) {
                var containers = new Stack<OfficeXmlNode>();
                foreach (var node in EnumerateComparableDescendants(cell)) {
                    if (node.IsNone) continue;
                    while (containers.Count > 0 && !node.IsInside(containers.Peek())) {
                        yield return "/" + containers.Pop().LocalName;
                    }
                    if (node.NamespaceId == W && node.LocalName is "tbl" or "tr" or "tc" or "sdt" or "customXml" or "txbxContent") {
                        containers.Push(node);
                        yield return node.LocalName + "/" + (node.Is(W, "sdt") ? node.Child(W, "sdtPr").Child(W, "tag").Attribute(W, "val") : node.Attribute(W, "element"));
                    }
                    if (node.Is(W, "p") && GetParagraphText(node) is { Length: > 0 } text)
                        yield return "p/" + text;
                    if (node.Is(Vml, "imagedata") || node.Is(Dml, "blip")) {
                        var id = node.Attribute(OfficeXmlNamespaces.Relationships, "id") ?? node.Attribute(OfficeXmlNamespaces.Relationships, "embed") ??
                            node.Attribute(OfficeXmlNamespaces.Relationships, "link");
                        if (id != null && WordPackageView.OwnedPartContaining(cell) is { } part)
                            yield return "picture/" + (part.HasExternalRelationship(id) ? GetRelationshipTarget(part, id) : GetImageFingerprintText(part, id));
                    }
                }
                while (containers.Count > 0) yield return "/" + containers.Pop().LocalName;
            }
        }
    }
}
