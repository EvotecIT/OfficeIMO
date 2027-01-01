using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        /// <summary>What a slide's tables are compared and written with.</summary>
        private sealed class TableEditContext {
            internal TableEditContext(OriginalPresentation original, LegacyPptWriter.LegacyPptWriterFontCatalog fonts,
                LegacyPptWriter.LegacyPptWriterPictureBulletCatalog pictureBullets,
                LegacyPptWriter.LegacyPptWriterInteractionCatalog interactions, PreservingInteractionContext interactionContext,
                LegacyPptProjectionMap projectionMap, ShapeIdAllocator shapeIds, IReadOnlyList<string> slideNames) {
                SlideNames = slideNames;
                Original = original;
                Fonts = fonts;
                PictureBullets = pictureBullets;
                Interactions = interactions;
                InteractionContext = interactionContext;
                ProjectionMap = projectionMap;
                ShapeIds = shapeIds;
            }

            internal OriginalPresentation Original { get; }
            internal LegacyPptWriter.LegacyPptWriterFontCatalog Fonts { get; }
            internal LegacyPptWriter.LegacyPptWriterPictureBulletCatalog PictureBullets { get; }
            internal LegacyPptWriter.LegacyPptWriterInteractionCatalog Interactions { get; }
            internal PreservingInteractionContext InteractionContext { get; }
            internal LegacyPptProjectionMap ProjectionMap { get; }
            internal ShapeIdAllocator ShapeIds { get; }
            internal IReadOnlyList<string> SlideNames { get; }
        }

        /// <summary>
        /// Turns the changed cells and borders of a table into edits of the shapes that draw them. A binary table is a group
        /// with a shape for every cell and lines for the borders, which can run along several cells.
        /// </summary>
        private static bool TryAddTableEdits(TableEditContext context, LegacyPptSlideProjection slide, LegacyPptRecord slideRecord,
            LegacyPptShapeProjection projection, LegacyPptProjectedShape current, LegacyPptBounds? changedBounds, IDictionary<uint, ProjectedShapeEdit> edits, out TableCopyEdit? copy, out string? reason) {
            copy = null;
            LegacyPptShape? shape = context.Original.FindTable(slide.PersistId, projection.OfficeArtShapeId);
            if (shape?.Table == null || context.Original.FindShape(current.Part.Name, projection.OpenXmlShapeId) is not PowerPointTable original) {
                reason = "its original cells could not be read again";
                return false;
            }
            var table = (PowerPointTable)current.Shape;
            OfficeXmlNode before = LegacyPptWriter.TableElementForWrite(context.Original.View.Resolve(current.Part.Name, original.XmlElement));
            OfficeXmlNode after = LegacyPptWriter.TableElementForWrite(current.Element);
            if (HidesText(after)) {
                reason = "a cell that a merged cell covers still has text, which a binary table cannot keep";
                return false;
            }
            copy = new TableCopyEdit(after, current.Part, context.SlideNames);
            if (LegacyPptWriter.ChangesTableLayout(before, after)) {
                return TryAddTableLayoutEdit(context, shape, slideRecord, original, current, changedBounds ?? projection.Bounds, copy, out reason);
            }
            if (!LegacyPptWriter.TryCompareTables(original, table, out List<LegacyPptWriter.TableCellChange> cells,
                    out List<LegacyPptWriter.TableBorderChange> borders, out string? problem)) {
                reason = "its changed cells cannot be written (" + problem?.TrimEnd('.') + ")";
                return false;
            }
            copy.Cells.AddRange(cells);
            copy.Borders.AddRange(borders);
            foreach (LegacyPptTableCell cell in shape.Table.Cells) {
                LegacyPptWriter.ShapePropertyPatch? properties = cells.FirstOrDefault(item => item.Row == cell.Row && item.Column == cell.Column)?.Properties;
                if (ChangesTextFit(before, cell, after, cell.Row, cell.Column, isNew: false)) {
                    reason = TextFitReason;
                    return false;
                }
                if (!TryCompareCellText(context, cell, before, after, table, cell.Row, cell.Column, out TextPatch? text, out problem)) {
                    reason = $"the text in row {cell.Row + 1}, column {cell.Column + 1} cannot be changed, because {problem}";
                    return false;
                }
                if (properties == null && text == null) continue;
                ProjectedShapeEdit edit = EditOf(edits, cell.SourceShape.ShapeId);
                edit.Properties = properties;
                edit.TextPatch = text;
                if (text != null) copy.Texts.Add((cell.Row, cell.Column));
            }
            if (borders.Count > 0 && !TryAddBorderEdits(context, shape, slideRecord, borders, edits, out reason)) return false;
            reason = null;
            return true;
        }

        private const string TextFitReason = "the way a cell fits its text changed, which a binary table does not have";

        private static bool ChangesTextFit(OfficeXmlNode before, LegacyPptTableCell source, OfficeXmlNode after, int row, int column, bool isNew) {
            string current = TextFit(after, row, column);
            return !(isNew && current.Length == 0) && current != TextFit(before, source.Row, source.Column);

            static string TextFit(OfficeXmlNode table, int row, int column) {
                OfficeXmlNode body = LegacyPptWriter.TableCellForWrite(table, row, column).Child(LegacyPptXml.A, "txBody").Child(LegacyPptXml.A, "bodyPr");
                return string.Concat(LegacyPptProjectionFingerprint.TextFits.Where(name => body.Child(LegacyPptXml.A, name).Exists)
                    .Select(name => LegacyPptXml.Digest(body.Child(LegacyPptXml.A, name))));
            }
        }

        private static bool HidesText(OfficeXmlNode table) => table.Children(LegacyPptXml.A, "tr").ToList().SelectMany(static row => row.Children(LegacyPptXml.A, "tc").ToList())
            .Any(static cell => (LegacyPptXml.Bool(cell, "hMerge") == true || LegacyPptXml.Bool(cell, "vMerge") == true)
                && cell.Child(LegacyPptXml.A, "txBody").SchemaDescendants(LegacyPptXml.A, "t").Any(static text => text.InnerText.Length > 0));

        /// <summary>
        /// Makes rows as high as their new text needs. PowerPoint does so itself when it shows the table, and then shrinks the
        /// whole table, letters included, to the height the file states.
        /// </summary>
        private static void GrowRows(TableEditContext context, LegacyPptSlideProjection slide, LegacyPptShapeProjection projection,
            LegacyPptProjectedShape current, TableCopyEdit edit) {
            if (context.Original.FindTable(slide.PersistId, projection.OfficeArtShapeId)?.Table is not { } source
                || context.Original.FindShape(current.Part.Name, projection.OpenXmlShapeId) is not PowerPointTable original) return;
            var table = (PowerPointTable)current.Shape;
            double[] before = PowerPointSlideImageRenderer.MeasureTableRowGrowth(original, original.Width.ToPoints(), original.Height.ToPoints()),
                after = PowerPointSlideImageRenderer.MeasureTableRowGrowth(table, table.Width.ToPoints(), table.Height.ToPoints());
            if (before.Length != after.Length || after.Length != source.RowHeights.Count) return;
            // PowerPoint can measure the text a little higher, and a row with some room to spare looks the same.
            int[] growth = after.Select((height, row) => height - before[row] is > 0.01D and var more ? (int)Math.Ceiling(more + 1D) * 8 : 0).ToArray();
            if (growth.All(static height => height == 0)) return;
            LegacyPptBounds bounds = edit.Bounds ?? projection.Bounds;
            edit.Bounds = new LegacyPptBounds(bounds.Left, bounds.Top, bounds.Width, checked(bounds.Height + growth.Sum()));
            edit.RowGrowth = growth;
            edit.RowHeights = source.RowHeights;
        }

        private static ProjectedShapeEdit EditOf(IDictionary<uint, ProjectedShapeEdit> edits, uint shapeId) {
            if (!edits.TryGetValue(shapeId, out ProjectedShapeEdit? edit)) {
                edits.Add(shapeId, edit = new ProjectedShapeEdit(bounds: null, interactions: null, rewriteAnimation: false, animation: null,
                    rewritePlaceholder: false, placeholder: null));
            }
            return edit;
        }

        private static bool TryCompareCellText(TableEditContext context, LegacyPptTableCell cell, OfficeXmlNode before, OfficeXmlNode after,
            PowerPointTable table, int row, int column, out TextPatch? patch, out string? reason) {
            patch = null;
            reason = null;
            OfficeXmlNode oldBody = LegacyPptWriter.TableCellForWrite(before, cell.Row, cell.Column).Child(LegacyPptXml.A, "txBody");
            OfficeXmlNode newBody = LegacyPptWriter.TableCellForWrite(after, row, column).Child(LegacyPptXml.A, "txBody");
            LegacyPptTextBody source = cell.SourceShape.TextBody;
            LegacyPptWriter.LegacyPptWriterShapeInteractions current = context.Interactions.Get(table, row, column);
            bool canEditLinks = LegacyPptShapeProjection.CanEditTextInteractions(source.Interactions, context.ProjectionMap.ProjectableSoundIds);
            IReadOnlyList<LinkTarget>? links = canEditLinks
                ? PairLinks(source.Interactions, current, context.InteractionContext, context.Interactions, context.ProjectionMap)
                : null;
            bool linksMatch = links == null || links.Count == source.Interactions.Count && links.All(link => link.Original != null
                && link.Original.Start == link.Current.Begin && link.Original.Start + link.Original.Length == link.Current.End);
            if (linksMatch && LegacyPptXml.Digest(oldBody) == LegacyPptXml.Digest(newBody)) return true;
            if (!canEditLinks && current.TextInteractions.Count > 0) {
                reason = "its original link or action has settings that cannot be written back";
                return false;
            }
            if (!LegacyPptShapeProjection.CanEditText(source)) {
                reason = "its original text records are damaged";
                return false;
            }
            return TryCreateTextPatch(context.Original, oldBody, originalTextBox: null, newBody, currentTextBox: null,
                context.Fonts, context.PictureBullets, links, out patch, out reason);
        }

        private static bool TryAddBorderEdits(TableEditContext context, LegacyPptShape shape, LegacyPptRecord slideRecord,
            IReadOnlyList<LegacyPptWriter.TableBorderChange> borders, IDictionary<uint, ProjectedShapeEdit> edits, out string? reason) {
            LegacyPptTable table = shape.Table!;
            if (!table.HasExplicitGridLines && table.Cells.Any(cell => cell.SourceShape.LineColor != null)) {
                reason = "its borders are the outlines of its cells, which cannot be changed one by one";
                return false;
            }
            // The anchors are in the units of the table's group, which are not always those of the decoded bounds.
            Dictionary<uint, LegacyPptRecord> records = ReadShapeContainers(slideRecord);
            var horizontal = new Dictionary<int, int>();
            var vertical = new Dictionary<int, int>();
            foreach (LegacyPptShape child in shape.Children) {
                if (!records.TryGetValue(child.ShapeId, out LegacyPptRecord? record) || FindChildAnchor(record) is not { } anchor) continue;
                horizontal[child.Bounds.Left] = anchor.ReadInt32(0);
                vertical[child.Bounds.Top] = anchor.ReadInt32(4);
                horizontal[checked(child.Bounds.Left + child.Bounds.Width)] = anchor.ReadInt32(8);
                vertical[checked(child.Bounds.Top + child.Bounds.Height)] = anchor.ReadInt32(12);
            }
            int[] columns = Boundaries(table.Cells.Min(cell => cell.SourceShape.Bounds.Left), table.ColumnWidths);
            int[] rows = Boundaries(table.Cells.Min(cell => cell.SourceShape.Bounds.Top), table.RowHeights);
            reason = "its original border lines are damaged";
            if (columns.Any(position => !horizontal.ContainsKey(position)) || rows.Any(position => !vertical.ContainsKey(position))) return false;

            var changesByLine = new Dictionary<uint, Dictionary<int, LegacyPptWriter.TableBorderChange>>();
            var missing = new List<LegacyPptWriter.TableBorderChange>();
            foreach (LegacyPptWriter.TableBorderChange change in borders) {
                LegacyPptShape? line = LegacyPptTable.FindLine(shape.Children, change.IsHorizontal,
                    change.IsHorizontal ? rows[change.Boundary] : columns[change.Boundary],
                    change.IsHorizontal ? columns[change.Place] : rows[change.Place]);
                if (line == null) {
                    missing.Add(change);
                    continue;
                }
                if (!changesByLine.TryGetValue(line.ShapeId, out Dictionary<int, LegacyPptWriter.TableBorderChange>? changes)) {
                    changesByLine.Add(line.ShapeId, changes = new Dictionary<int, LegacyPptWriter.TableBorderChange>());
                }
                changes[change.Place] = change;
            }
            uint? drawingId = slideRecord.DescendantsAndSelf().FirstOrDefault(record => record.Type == OfficeArtDgForLayout)?.Instance;
            foreach (LegacyPptShape line in shape.Children.Where(child => changesByLine.ContainsKey(child.ShapeId))) {
                Dictionary<int, LegacyPptWriter.TableBorderChange> changes = changesByLine[line.ShapeId];
                bool isHorizontal = changes.Values.First().IsHorizontal;
                int[] positions = isHorizontal ? columns : rows;
                Dictionary<int, int> anchors = isHorizontal ? horizontal : vertical;
                int start = isHorizontal ? line.Bounds.Left : line.Bounds.Top;
                int end = checked(start + (isHorizontal ? line.Bounds.Width : line.Bounds.Height));
                if (!records.TryGetValue(line.ShapeId, out LegacyPptRecord? record) || FindChildAnchor(record) == null) return false;
                // The line is split where a changed border meets one that stays.
                var parts = new List<LinePart>();
                string? previous = null;
                for (int place = 0; place < positions.Length - 1; place++) {
                    if (positions[place + 1] <= start || positions[place] >= end) continue;
                    changes.TryGetValue(place, out LegacyPptWriter.TableBorderChange? change);
                    string key = change?.Properties.Key ?? string.Empty;
                    if (parts.Count > 0 && key == previous) {
                        parts[parts.Count - 1].End = anchors[positions[place + 1]];
                        continue;
                    }
                    parts.Add(new LinePart(line.ShapeId, anchors[positions[place]], anchors[positions[place + 1]], change?.Properties));
                    previous = key;
                }
                parts[0].Start = anchors[start];
                parts[parts.Count - 1].End = anchors[end];
                foreach (LinePart part in parts.Skip(1)) {
                    if (!context.ShapeIds.TryAllocate(drawingId, slideRecord, out uint shapeId)) {
                        reason = "its slide has no room for more border lines";
                        return false;
                    }
                    part.ShapeId = shapeId;
                }
                ProjectedShapeEdit edit = EditOf(edits, line.ShapeId);
                edit.LineParts = parts;
                edit.LineIsHorizontal = isHorizontal;
            }
            foreach (LegacyPptWriter.TableBorderChange change in missing) {
                if (change.Border?.IsVisible != true) continue;
                if (!context.ShapeIds.TryAllocate(drawingId, slideRecord, out uint shapeId)) {
                    reason = "its slide has no room for more border lines";
                    return false;
                }
                int left = horizontal[columns[change.IsHorizontal ? change.Place : change.Boundary]];
                int top = vertical[rows[change.IsHorizontal ? change.Boundary : change.Place]];
                EditOf(edits, shape.Children[shape.Children.Count - 1].ShapeId).FollowingShapes.Add(LegacyPptWriter.BuildTableGridLineRecord(
                    shapeId, change.Border, left, top,
                    change.IsHorizontal ? horizontal[columns[change.Place + 1]] - left : 0,
                    change.IsHorizontal ? 0 : vertical[rows[change.Place + 1]] - top));
            }
            reason = null;
            return true;
        }

        private static int[] Boundaries(int origin, IReadOnlyList<int> sizes) {
            var result = new int[sizes.Count + 1];
            result[0] = origin;
            for (int index = 0; index < sizes.Count; index++) result[index + 1] = checked(result[index] + sizes[index]);
            return result;
        }

        private static Dictionary<uint, LegacyPptRecord> ReadShapeContainers(LegacyPptRecord slide) {
            var result = new Dictionary<uint, LegacyPptRecord>();
            foreach (LegacyPptRecord shape in slide.DescendantsAndSelf().Where(record => record.Type == OfficeArtSpContainer)) {
                LegacyPptRecord? fsp = shape.Children.FirstOrDefault(child => child.Type == OfficeArtFsp && child.PayloadLength >= 4);
                if (fsp != null) result[fsp.ReadUInt32(0)] = shape;
            }
            return result;
        }

        private static LegacyPptRecord? FindChildAnchor(LegacyPptRecord shape) =>
            shape.Children.FirstOrDefault(child => child.Type == OfficeArtChildAnchor && child.PayloadLength == 16);

        /// <summary>Writes a border line, which becomes several when only some of its cells got another border.</summary>
        private static byte[] BuildLineParts(LegacyPptRecord line, ProjectedShapeEdit edit) => Concat(edit.LineParts!.Select(part =>
            BuildRecord(line.Version, line.Instance, line.Type, Concat(line.Children.Select(child => {
                byte[] bytes = child.CopyRecordBytes();
                if (child.Type == OfficeArtFsp) {
                    WriteUInt32(bytes, 8, part.ShapeId);
                    if (part.Properties != null && !line.Children.Any(other => other.Type == OfficeArtFopt)) {
                        bytes = Concat(new[] { bytes, part.Properties.Apply(null) });
                    }
                } else if (child.Type == OfficeArtChildAnchor) {
                    WriteInt32(bytes, edit.LineIsHorizontal ? 8 : 12, part.Start);
                    WriteInt32(bytes, edit.LineIsHorizontal ? 16 : 20, part.End);
                } else if (child.Type is OfficeArtFopt or OfficeArtTertiaryFopt && part.Properties != null) {
                    bytes = part.Properties.Apply(child);
                }
                return bytes;
            })))));

        private sealed class LinePart {
            internal LinePart(uint shapeId, int start, int end, LegacyPptWriter.ShapePropertyPatch? properties) {
                ShapeId = shapeId;
                Start = start;
                End = end;
                Properties = properties;
            }

            internal uint ShapeId { get; set; }
            internal int Start { get; set; }
            internal int End { get; set; }
            internal LegacyPptWriter.ShapePropertyPatch? Properties { get; }
        }

        /// <summary>Gives new shapes of existing slides their identifiers and keeps the counts that go with them.</summary>
        private sealed class ShapeIdAllocator {
            private const uint ClusterSize = 1024;
            private readonly List<KeyValuePair<uint, uint>> _clusters;
            private readonly Dictionary<uint, (int Count, uint Last)> _added = new();
            private uint _highest;

            internal ShapeIdAllocator(LegacyPptPackage package) {
                LegacyPptRecord document = LegacyPptRecordReader.ReadSingle(package.PersistObjects[package.DocumentPersistId].RecordBytes, 0,
                    new LegacyPptImportOptions());
                LegacyPptRecord? group = document.DescendantsAndSelf().FirstOrDefault(record => record.Type == OfficeArtDgg);
                if (group == null || !TryReadDggClusters(group, out _clusters)) _clusters = new List<KeyValuePair<uint, uint>>();
            }

            internal bool HasChanges => _added.Count > 0;

            /// <summary>Takes shapes that are gone off the counts.</summary>
            internal void Release(uint drawingId, int count) {
                _added.TryGetValue(drawingId, out (int Count, uint Last) added);
                _added[drawingId] = (added.Count - count, added.Last);
            }

            internal bool TryAllocate(uint? drawingId, LegacyPptRecord slide, out uint shapeId) {
                shapeId = 0;
                if (drawingId == null) return false;
                int index = _clusters.FindLastIndex(cluster => cluster.Key == drawingId && cluster.Value < ClusterSize);
                if (index < 0) return false;
                uint start = checked((uint)(index + 1) * ClusterSize);
                uint next = _clusters[index].Value;
                foreach (uint used in ReadShapeContainers(slide).Keys) {
                    if (used >= start && used < start + ClusterSize) next = Math.Max(next, used - start + 1U);
                }
                if (next >= ClusterSize) return false;
                shapeId = start + next;
                _highest = Math.Max(_highest, shapeId);
                _clusters[index] = new KeyValuePair<uint, uint>(drawingId.Value, next + 1U);
                _added.TryGetValue(drawingId.Value, out (int Count, uint Last) added);
                _added[drawingId.Value] = (added.Count + 1, shapeId);
                return true;
            }

            /// <summary>Updates the shape count and the last identifier of a slide that got shapes.</summary>
            internal byte[] UpdateSlide(byte[] slideBytes) {
                LegacyPptRecord slide = LegacyPptRecordReader.ReadSingle(slideBytes, 0, new LegacyPptImportOptions());
                LegacyPptRecord? drawing = slide.DescendantsAndSelf().FirstOrDefault(record => record.Type == OfficeArtDgForLayout);
                if (drawing == null || !_added.TryGetValue(drawing.Instance, out (int Count, uint Last) added)) return slideBytes;
                byte[] bytes = drawing.CopyRecordBytes();
                WriteUInt32(bytes, 8, (uint)Math.Max(0L, drawing.ReadUInt32(0) + (long)added.Count));
                if (added.Last != 0U) WriteUInt32(bytes, 12, added.Last);
                return TryReplaceDescendant(slide, drawing.Offset, bytes, out byte[] updated) ? updated : slideBytes;
            }

            internal bool TryUpdateDocument(LegacyPptPackage package, byte[]? currentDocumentBytes, out byte[] bytes) {
                bytes = currentDocumentBytes ?? package.PersistObjects[package.DocumentPersistId].RecordBytes;
                LegacyPptRecord document = LegacyPptRecordReader.ReadSingle(bytes, 0, new LegacyPptImportOptions());
                LegacyPptRecord? group = document.DescendantsAndSelf().FirstOrDefault(record => record.Type == OfficeArtDgg);
                if (group == null) return false;
                byte[] updated = group.CopyRecordBytes();
                WriteUInt32(updated, 8, Math.Max(group.ReadUInt32(0), _highest + 1U));
                WriteUInt32(updated, 16, (uint)Math.Max(0L, group.ReadUInt32(8) + _added.Values.Sum(added => (long)added.Count)));
                for (int index = 0; index < _clusters.Count; index++) WriteUInt32(updated, 28 + index * 8, _clusters[index].Value);
                return TryReplaceDescendant(document, group.Offset, updated, out bytes);
            }
        }
    }
}
