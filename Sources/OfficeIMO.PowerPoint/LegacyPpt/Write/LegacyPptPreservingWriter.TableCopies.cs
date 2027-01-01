using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        private const ushort OfficeCopy = 0x03A9;
        private const string OfficeCopyFrame = "drs/e2oDoc.xml";
        private const string OfficeCopyFrameRelationships = "drs/_rels/e2oDoc.xml.rels";
        private const string OfficeCopyChecksums = "drs/downrev.xml";
        private const int MaximumOfficeCopyBytes = 8 * 1024 * 1024;
        private static readonly XNamespace DrawingNamespace = OfficeXmlNamespaces.KnownUri(A)!;
        private static readonly XNamespace PresentationNamespace = OfficeXmlNamespaces.KnownUri(P)!;
        private static readonly XNamespace RelationshipNamespace = OfficeXmlNamespaces.KnownUri(R)!;
        private static readonly XNamespace PackageRelationshipNamespace = OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.PackageRelationships)!;
        private static readonly string[] CellPropertyOrder = {
            "lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D",
            "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"
        };

        /// <summary>
        /// What changed in a table, for the Open XML copy that PowerPoint 2007 and later keep with its group (metroBlob in
        /// [MS-ODRAW]). PowerPoint shows that copy and not the shapes, so it has to state the same as they do.
        /// </summary>
        private sealed partial class TableCopyEdit {
            private readonly OfficeXmlNode _table;
            private readonly LegacyPptPartView _slide;
            private readonly IReadOnlyList<string> _slideNames;

            /// <param name="table">The edited table.</param>
            /// <param name="slide">The slide it is on.</param>
            /// <param name="slideNames">The part names of the slides in their order, or none when links cannot state their numbers.</param>
            internal TableCopyEdit(OfficeXmlNode table, LegacyPptPartView slide, IReadOnlyList<string> slideNames) {
                _table = table;
                _slide = slide;
                _slideNames = slideNames;
            }

            /// <summary>Gets or sets the new place and size of the table.</summary>
            internal LegacyPptBounds? Bounds { get; set; }

            internal List<LegacyPptWriter.TableCellChange> Cells { get; } = new();
            internal List<LegacyPptWriter.TableBorderChange> Borders { get; } = new();

            /// <summary>Gets the places of the cells with other text.</summary>
            internal List<(int Row, int Column)> Texts { get; } = new();

            /// <summary>
            /// Gets or sets how much higher each row gets, in master units, or null when all of them stay. The new bounds include it.
            /// </summary>
            internal int[]? RowGrowth { get; set; }

            /// <summary>Gets or sets the original heights of the rows, when some of them grow.</summary>
            internal IReadOnlyList<int>? RowHeights { get; set; }

            /// <summary>
            /// Gets whether the cells must lose their own copies. Each has a checksum of its text and place, and PowerPoint does
            /// not use the copy of the table when one of them no longer matches.
            /// </summary>
            internal bool OutdatesCells => Texts.Count > 0 || RowGrowth != null || Layout != null;

            /// <summary>Applies the changes to the copy of the frame, or returns false when it is not a copy of this table or cannot state them.</summary>
            internal bool TryApply(XElement frame, XElement relationships) {
                XElement? table = frame.Element(DrawingNamespace + "graphic")?.Element(DrawingNamespace + "graphicData")?.Element(DrawingNamespace + "tbl");
                if (table == null) return false;
                if (Layout != null) {
                    if (!TryApplyLayout(table, Layout)) return false;
                }
                XElement[] columns = table.Element(DrawingNamespace + "tblGrid")?.Elements(DrawingNamespace + "gridCol").ToArray() ?? Array.Empty<XElement>();
                XElement[] rows = table.Elements(DrawingNamespace + "tr").ToArray();
                XElement[][] cells = rows.Select(row => row.Elements(DrawingNamespace + "tc").ToArray()).ToArray();
                if (rows.Length != _table.Children(A, "tr").Count || columns.Length != _table.Child(A, "tblGrid").Children(A, "gridCol").Count
                    || cells.Any(row => row.Length != columns.Length)) return false;
                foreach (LegacyPptWriter.TableCellChange change in Cells) {
                    ApplyCell(change, Properties(cells[change.Row][change.Column]),
                        LegacyPptWriter.TableCellForWrite(_table, change.Row, change.Column).Child(A, "tcPr"));
                    if (change.Alignment != null && cells[change.Row][change.Column].Element(DrawingNamespace + "txBody")?.Element(DrawingNamespace + "p") is { } paragraph) {
                        if (paragraph.Element(DrawingNamespace + "pPr") == null) paragraph.AddFirst(new XElement(DrawingNamespace + "pPr"));
                        paragraph.Element(DrawingNamespace + "pPr")!.SetAttributeValue("algn", change.Alignment);
                    }
                }
                foreach (LegacyPptWriter.TableBorderChange change in Borders) {
                    // The line is the lower or right one of the cell before it and the upper or left one of the cell after it.
                    if (change.Boundary > 0) ApplyBorder(change, cells, change.Boundary - 1, change.IsHorizontal ? "lnB" : "lnR");
                    if (change.Boundary < (change.IsHorizontal ? rows.Length : columns.Length)) {
                        ApplyBorder(change, cells, change.Boundary, change.IsHorizontal ? "lnT" : "lnL");
                    }
                }
                if (Texts.Count > 0) frame.SetAttributeValue(XNamespace.Xmlns + "r", RelationshipNamespace.NamespaceName);
                foreach ((int row, int column) in Texts) {
                    if (!TryApplyText(cells[row][column], LegacyPptWriter.TableCellForWrite(_table, row, column).Child(A, "txBody"), relationships)) return false;
                }
                return Bounds is not { } bounds || TryApplyBounds(frame, columns, rows, bounds);
            }

            private bool TryApplyBounds(XElement frame, XElement[] columns, XElement[] rows, LegacyPptBounds bounds) {
                XElement? transform = frame.Element(PresentationNamespace + "xfrm");
                XElement? offset = transform?.Element(DrawingNamespace + "off"), extent = transform?.Element(DrawingNamespace + "ext");
                if (offset == null || extent == null) return false;
                offset.SetAttributeValue("x", Format(ToEmus(bounds.Left)));
                offset.SetAttributeValue("y", Format(ToEmus(bounds.Top)));
                long width = ToEmus(bounds.Width), height = ToEmus(bounds.Height);
                extent.SetAttributeValue("cx", Format(width));
                extent.SetAttributeValue("cy", Format(height));
                if (!TryStretch(columns, "w", width) || !TryStretch(rows, "h", height - ToEmus(RowGrowth?.Sum() ?? 0))) return false;
                for (int row = 0; row < RowGrowth?.Length; row++) {
                    rows[row].SetAttributeValue("h", Format(OfficeXmlViewValues.ParseInt64((string?)rows[row].Attribute("h"))!.Value + ToEmus(RowGrowth[row])));
                }
                return true;
            }

            private static long ToEmus(int masterUnits) => LegacyPptGroupCoordinates.ToEmus(masterUnits);

            /// <summary>Gives the columns or rows a new total, as the group does with the shapes in it.</summary>
            private static bool TryStretch(XElement[] parts, string attribute, long total) {
                var ends = new long[parts.Length];
                long sum = 0;
                for (int index = 0; index < parts.Length; index++) {
                    if (OfficeXmlViewValues.ParseInt64((string?)parts[index].Attribute(attribute)) is not ({ } size and >= 0 and <= int.MaxValue)) return false;
                    ends[index] = sum += size;
                }
                if (sum == 0 || Math.Abs(sum - total) < LegacyPptGroupCoordinates.ToEmus(1)) return true;
                long start = 0;
                for (int index = 0; index < parts.Length; index++) {
                    long end = (long)Math.Round(ends[index] * ((double)total / sum));
                    parts[index].SetAttributeValue(attribute, Format(end - start));
                    start = end;
                }
                return true;
            }

            private static void ApplyCell(LegacyPptWriter.TableCellChange change, XElement properties, OfficeXmlNode current) {
                if (change.Margins != null) {
                    string[] margins = { "marL", "marT", "marR", "marB" };
                    for (int side = 0; side < margins.Length; side++) properties.SetAttributeValue(margins[side], Format(change.Margins[side]));
                }
                if (change.ChangesAnchor) {
                    properties.SetAttributeValue("anchor", current.Attribute("anchor") ?? "t");
                    properties.SetAttributeValue("anchorCtr", current.Attribute("anchorCtr"));
                }
                if (change.ChangesDirection) properties.SetAttributeValue("vert", current.Attribute("vert") ?? "horz");
                if (!change.ChangesFill) return;
                foreach (string name in CellPropertyOrder.Where(name => name.EndsWith("Fill", StringComparison.Ordinal))) {
                    properties.Elements(DrawingNamespace + name).Remove();
                }
                OfficeXmlNode fill = LegacyPptWriter.TableCellFill(current);
                if (fill.Exists) InsertOrdered(properties, ToElement(fill));
                else if (!change.IsFilled) InsertOrdered(properties, new XElement(DrawingNamespace + "noFill"));
            }

            private void ApplyBorder(LegacyPptWriter.TableBorderChange change, XElement[][] cells, int beside, string name) {
                int row = change.IsHorizontal ? beside : change.Place, column = change.IsHorizontal ? change.Place : beside;
                SetBorder(cells[row][column], name, change);
                // The sides of a merged cell can also be stated by the cell it starts with.
                int firstRow = row, firstColumn = column;
                while (firstColumn > 0 && IsSet(cells[row][firstColumn], "hMerge")) firstColumn--;
                while (firstRow > 0 && IsSet(cells[firstRow][column], "vMerge")) firstRow--;
                if (firstRow != row || firstColumn != column) SetBorder(cells[firstRow][firstColumn], name, change);
            }

            private static bool IsSet(XElement cell, string attribute) => OfficeXmlViewValues.ParseBoolean((string?)cell.Attribute(attribute)) == true;

            private static void SetBorder(XElement cell, string name, LegacyPptWriter.TableBorderChange change) {
                XElement properties = Properties(cell);
                XElement? old = properties.Element(DrawingNamespace + name);
                old?.Remove();
                // Line ends, corners and dashes that the edit doesn't touch stay, as they do in the shapes.
                if (old?.Element(DrawingNamespace + "noFill") != null) old = null;
                var line = new XElement(DrawingNamespace + name);
                if (change.Border is not { IsVisible: true } side) {
                    line.Add(new XAttribute("w", "0"), new XElement(DrawingNamespace + "noFill"));
                    InsertOrdered(properties, line);
                    return;
                }
                bool isDouble = side.LineKind == OfficeBorderLineKind.Double;
                var color = new XElement(DrawingNamespace + "srgbClr", new XAttribute("val", side.Color.ToRgbHex()));
                if (side.Color.A < 255) {
                    color.Add(new XElement(DrawingNamespace + "alpha", new XAttribute("val", Format((long)Math.Round(side.Color.A * 100000D / 255D)))));
                }
                line.Add(new XAttribute("w", Format((long)Math.Round(side.Width.ToPoints() * (isDouble ? 3D : 1D) * 12700D, MidpointRounding.AwayFromZero))),
                    new XAttribute("cap", (string?)old?.Attribute("cap") ?? "flat"), new XAttribute("cmpd", isDouble ? "dbl" : "sng"), new XAttribute("algn", (string?)old?.Attribute("algn") ?? "ctr"),
                    new XElement(DrawingNamespace + "solidFill", color));
                XElement? dash = change.Properties.Changes(0x01CE) ? null : old?.Elements().FirstOrDefault(static item => item.Name.LocalName is "prstDash" or "custDash");
                line.Add(dash ?? new XElement(DrawingNamespace + "prstDash", new XAttribute("val", PowerPointStrokeDash.ToToken(side.DashStyle))),
                    old?.Elements().Where(static item => item.Name.LocalName is "round" or "bevel" or "miter" or "headEnd" or "tailEnd" or "extLst"));
                InsertOrdered(properties, line);
            }

            private bool TryApplyText(XElement cell, OfficeXmlNode current, XElement relationships) {
                XElement? body = cell.Element(DrawingNamespace + "txBody");
                if (body == null) {
                    cell.AddFirst(body = new XElement(DrawingNamespace + "txBody", new XElement(DrawingNamespace + "bodyPr"), new XElement(DrawingNamespace + "lstStyle")));
                }
                body.Elements(DrawingNamespace + "p").Remove();
                foreach (OfficeXmlNode paragraph in current.Children(A, "p")) {
                    XElement copy = ToElement(paragraph);
                    // The shapes have no place for the color of a link, which is the one of the theme there.
                    foreach (XElement extensions in copy.Descendants(DrawingNamespace + "extLst").Where(static list => PowerPointTextHyperlinkColor.IsLink(list.Parent)).ToList()) {
                        extensions.Elements().Where(static item => PowerPointTextHyperlinkColor.IsColorExtension((string?)item.Attribute("uri"))).Remove();
                        if (!extensions.HasElements) extensions.Remove();
                    }
                    foreach (XAttribute reference in copy.DescendantsAndSelf().Attributes()
                        .Where(attribute => attribute.Name.Namespace == RelationshipNamespace && attribute.Value.Length > 0)) {
                        if (!_slide.TryGetRelationship(reference.Value, out LegacyPptRelationshipView link)) return false;
                        if (link.IsExternal) {
                            reference.Value = AddRelationship(relationships, link);
                            continue;
                        }
                        // Pictures and sounds are parts of the presentation that the copy cannot refer to. Slides have their number instead.
                        int number = !link.IsType(LegacyPptPackageView.SlideRelationshipType) || link.TargetPart.IsNone ? -1
                            : _slideNames.ToList().IndexOf(link.TargetPart.Name);
                        if (number < 0) return false;
                        reference.Value = string.Empty;
                        reference.Parent!.SetAttributeValue("action", PowerPointHyperlinkResolver.SlideJumpAction + "?num=" + Format(number + 1));
                    }
                    body.Add(copy);
                }
                return true;
            }

            private static string AddRelationship(XElement relationships, LegacyPptRelationshipView link) {
                XNamespace space = PackageRelationshipNamespace;
                var used = new HashSet<string>(relationships.Elements(space + "Relationship").Select(item => (string?)item.Attribute("Id") ?? string.Empty), StringComparer.Ordinal);
                int number = used.Count + 1;
                while (used.Contains("rId" + number)) number++;
                relationships.Add(new XElement(space + "Relationship", new XAttribute("Id", "rId" + number), new XAttribute("Type", link.Type),
                    new XAttribute("Target", link.Target), new XAttribute("TargetMode", "External")));
                return "rId" + number;
            }

            private static XElement Properties(XElement cell) {
                XElement? properties = cell.Element(DrawingNamespace + "tcPr");
                if (properties != null) return properties;
                properties = new XElement(DrawingNamespace + "tcPr");
                if (cell.Element(DrawingNamespace + "txBody") is { } text) text.AddAfterSelf(properties);
                else cell.AddFirst(properties);
                return properties;
            }

            private static void InsertOrdered(XElement properties, XElement child) {
                int place = Array.IndexOf(CellPropertyOrder, child.Name.LocalName);
                XElement? next = properties.Elements().FirstOrDefault(element => Array.IndexOf(CellPropertyOrder, element.Name.LocalName) > place);
                if (next != null) next.AddBeforeSelf(child);
                else properties.Add(child);
            }

            private static XElement ToElement(OfficeXmlNode node) {
                XElement element = XElement.Parse(node.OuterXmlText(), LoadOptions.PreserveWhitespace);
                element.DescendantsAndSelf().Attributes().Where(attribute => attribute.IsNamespaceDeclaration).Remove();
                return element;
            }
        }

        /// <summary>
        /// Brings the Open XML copy of a table in line with its shapes. A copy that cannot be changed is left out, and
        /// PowerPoint then reads the table from the shapes.
        /// </summary>
        private static byte[] RewriteTableCopy(byte[] shapeContainer, TableCopyEdit edit) {
            LegacyPptRecord container = ReadRecord(shapeContainer);
            // The copy has a checksum of the group's properties. The heights of its rows are the only one that an edit changes.
            bool outdatesChecksum = edit.Layout is { } layout && container.Children.Any(child => child.Type is OfficeArtFopt or OfficeArtTertiaryFopt
                && !LegacyPptWriter.RewriteComplexProperty(child, TableRowHeights, _ => LegacyPptWriter.BuildTableRowHeights(layout.RowHeights)).AsSpan().SequenceEqual(child.CopyRecordBytes()));
            return BuildRecord(container.Version, container.Instance, container.Type, Concat(container.Children.Select(child =>
                child.Type is OfficeArtFopt or OfficeArtTertiaryFopt
                    ? LegacyPptWriter.RewriteComplexProperty(child, OfficeCopy, package => TryRewriteTableCopy(package, edit, outdatesChecksum, out byte[]? changed) ? changed : null)
                    : child.CopyRecordBytes())));
        }

        /// <summary>
        /// Brings the groups of tables in line with their edits once all of their shapes are written: rows that grew move what
        /// lies below them, and cells lose copies that no longer match.
        /// </summary>
        private static byte[] FinishTables(byte[] slide, IReadOnlyDictionary<uint, ProjectedShapeEdit> edits) {
            if (!edits.Values.Any(edit => edit.TableCopy is { OutdatesCells: true })) return slide;
            return Finish(ReadRecord(slide));

            byte[] Finish(LegacyPptRecord record) {
                if (record.Version != 0x0F || record.Children.Count == 0) return record.CopyRecordBytes();
                if (record.Type == OfficeArtSpgrContainer && record.Children.FirstOrDefault(IsGroupDescriptor) is { } group
                    && edits.TryGetValue(group.Children.First(child => child.Type == OfficeArtFsp).ReadUInt32(0), out ProjectedShapeEdit? edit)
                    && edit.TableCopy is { OutdatesCells: true } table) return FinishTable(record, group, table);
                return BuildRecord(record.Version, record.Instance, record.Type, Concat(record.Children.Select(Finish)));
            }
        }

        private static byte[] FinishTable(LegacyPptRecord table, LegacyPptRecord group, TableCopyEdit edit) {
            if (edit.Layout != null) return BuildTableLayout(table, group, edit);
            LegacyPptRecord area = group.Children.First(child => child.Type == OfficeArtFspgr);
            int top = area.ReadInt32(4), bottom = area.ReadInt32(12);
            bool hasCopy = group.Children.Any(child => child.Type is OfficeArtFopt or OfficeArtTertiaryFopt && LegacyPptWriter.HasComplexProperty(child, OfficeCopy));
            return BuildRecord(table.Version, table.Instance, table.Type, Concat(table.Children.Select(shape =>
                shape.Type != OfficeArtSpContainer ? shape.CopyRecordBytes() : BuildRecord(shape.Version, shape.Instance, shape.Type, Concat(shape.Children.Select(child => {
                    if (child.Type is OfficeArtFspgr or OfficeArtChildAnchor && child.PayloadLength == 16) {
                        byte[] bytes = child.CopyRecordBytes();
                        // The group itself can lie in another one, whose units its own anchor has.
                        if (edit.RowGrowth == null || ReferenceEquals(shape, group) && child.Type == OfficeArtChildAnchor) return bytes;
                        WriteInt32(bytes, 12, Move(child.ReadInt32(4)));
                        WriteInt32(bytes, 20, Move(child.ReadInt32(12)));
                        return bytes;
                    }
                    return hasCopy && !ReferenceEquals(shape, group) && child.Type is OfficeArtFopt or OfficeArtTertiaryFopt
                        ? LegacyPptWriter.RewriteComplexProperty(child, OfficeCopy, static _ => null) : child.CopyRecordBytes();
                }))))));

            // A group with coarser units than the slide gets finer ones, so that rounding moves no row.
            int Move(int position) {
                double scale = ((double)bottom - top) / (edit.Bounds!.Value.Height - edit.RowGrowth!.Sum());
                double finer = scale is > 0D and < 0.5D ? Math.Ceiling(1D / scale) : 1D;
                double start = top, result = position, total = edit.RowHeights!.Sum(height => (double)height);
                for (int row = 0; row < edit.RowGrowth!.Length && start < position; row++) {
                    double height = edit.RowHeights![row] / total * ((double)bottom - top);
                    if (height > 0D) result += edit.RowGrowth[row] * scale * Math.Min(1D, (position - start) / height);
                    start += height;
                }
                // Finer units start at zero, so that they don't grow into the range that stands for another unit.
                return checked((int)Math.Round((finer > 1D ? 0D : top) + (result - top) * finer));
            }
        }

        private static bool TryRewriteTableCopy(byte[] package, TableCopyEdit edit, bool outdatesChecksum, out byte[]? changed) {
            changed = null;
            if (package.Length > MaximumOfficeCopyBytes) return false;
            OfficeArchiveSafety.ZipCentralDirectoryScanResult directory = OfficeArchiveSafety.ScanZipCentralDirectory(package, entryLimit: 64);
            if (!directory.IsValid || directory.LimitExceeded) return false;
            try {
                using var target = new MemoryStream();
                using (var source = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read))
                using (var archive = new ZipArchive(target, ZipArchiveMode.Create, leaveOpen: true)) {
                    if (source.GetEntry(OfficeCopyFrame) is not { Length: <= MaximumOfficeCopyBytes } frame) return false;
                    ZipArchiveEntry? links = source.GetEntry(OfficeCopyFrameRelationships);
                    if (links?.Length > MaximumOfficeCopyBytes) return false;
                    XDocument document = Load(frame);
                    XDocument relationships = links == null ? new XDocument(new XElement(PackageRelationshipNamespace + "Relationships")) : Load(links);
                    if (document.Root == null || relationships.Root == null || !edit.TryApply(document.Root, relationships.Root)) return false;
                    long copied = 0;
                    foreach (ZipArchiveEntry entry in source.Entries) {
                        if ((copied += entry.Length) > MaximumOfficeCopyBytes * 4L) return false;
                        ZipArchiveEntry copy = archive.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                        copy.LastWriteTime = entry.LastWriteTime;
                        if (entry.FullName is OfficeCopyFrame or OfficeCopyFrameRelationships) {
                            Write(copy, entry.FullName == OfficeCopyFrame ? document : relationships);
                            continue;
                        }
                        if (outdatesChecksum && entry.FullName == OfficeCopyChecksums && entry.Length <= MaximumOfficeCopyBytes) {
                            // Office uses the copy, whatever the shapes say, when the checksum is empty ([MS-OI29500] 3.1.4.2.1.2).
                            XDocument checksums = Load(entry);
                            checksums.Root?.SetAttributeValue("shapeCheckSum", string.Empty);
                            Write(copy, checksums);
                            continue;
                        }
                        using Stream input = entry.Open();
                        using Stream output = copy.Open();
                        input.CopyTo(output);
                    }
                    if (links == null && relationships.Root.HasElements) {
                        ZipArchiveEntry added = archive.CreateEntry(OfficeCopyFrameRelationships, CompressionLevel.Optimal);
                        added.LastWriteTime = LegacyPptWriter.DeterministicZipTimestamp;
                        Write(added, relationships);
                    }
                }
                changed = target.ToArray();
                return true;
            } catch (Exception exception) when (exception is InvalidDataException or IOException or XmlException or NotSupportedException) {
                return false;
            }

            static XDocument Load(ZipArchiveEntry entry) {
                using Stream input = entry.Open();
                return PowerPointXmlReader.LoadPackagePartXml(input, LoadOptions.PreserveWhitespace, MaximumOfficeCopyBytes);
            }

            static void Write(ZipArchiveEntry entry, XDocument document) {
                using Stream output = entry.Open();
                using XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new System.Text.UTF8Encoding(false) });
                document.Save(writer);
            }
        }
    }
}
