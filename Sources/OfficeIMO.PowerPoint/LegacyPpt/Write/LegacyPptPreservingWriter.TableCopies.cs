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
        private const int MaximumOfficeCopyBytes = 8 * 1024 * 1024;
        private static readonly XNamespace DrawingNamespace = OfficeXmlNamespaces.KnownUri(A)!;
        private static readonly XNamespace PresentationNamespace = OfficeXmlNamespaces.KnownUri(P)!;
        private static readonly string[] CellPropertyOrder = {
            "lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D",
            "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"
        };

        /// <summary>
        /// What changed in a table, for the Open XML copy that PowerPoint 2007 and later keep with its group (metroBlob in
        /// [MS-ODRAW]). PowerPoint shows that copy and not the shapes, so it has to state the same as they do.
        /// </summary>
        private sealed class TableCopyEdit {
            private readonly OfficeXmlNode _table;

            internal TableCopyEdit(OfficeXmlNode table) => _table = table;

            /// <summary>Gets or sets the new place and size of the table.</summary>
            internal LegacyPptBounds? Bounds { get; set; }

            internal List<LegacyPptWriter.TableCellChange> Cells { get; } = new();
            internal List<LegacyPptWriter.TableBorderChange> Borders { get; } = new();

            /// <summary>Gets the places of the cells with other text.</summary>
            internal List<(int Row, int Column)> Texts { get; } = new();

            /// <summary>Applies the changes to the copy of the frame, or returns false when it is not a copy of this table.</summary>
            internal bool TryApply(XElement frame) {
                XElement? table = frame.Element(DrawingNamespace + "graphic")?.Element(DrawingNamespace + "graphicData")?.Element(DrawingNamespace + "tbl");
                if (table == null) return false;
                XElement[] columns = table.Element(DrawingNamespace + "tblGrid")?.Elements(DrawingNamespace + "gridCol").ToArray() ?? Array.Empty<XElement>();
                XElement[] rows = table.Elements(DrawingNamespace + "tr").ToArray();
                XElement[][] cells = rows.Select(row => row.Elements(DrawingNamespace + "tc").ToArray()).ToArray();
                if (rows.Length != _table.Children(A, "tr").Count || columns.Length != _table.Child(A, "tblGrid").Children(A, "gridCol").Count
                    || cells.Any(row => row.Length != columns.Length)) return false;
                foreach (LegacyPptWriter.TableCellChange change in Cells) {
                    ApplyCell(change, Properties(cells[change.Row][change.Column]),
                        LegacyPptWriter.TableCellForWrite(_table, change.Row, change.Column).Child(A, "tcPr"));
                }
                foreach (LegacyPptWriter.TableBorderChange change in Borders) {
                    // The line is the lower or right one of the cell before it and the upper or left one of the cell after it.
                    if (change.Boundary > 0) ApplyBorder(change, cells, change.Boundary - 1, change.IsHorizontal ? "lnB" : "lnR");
                    if (change.Boundary < (change.IsHorizontal ? rows.Length : columns.Length)) {
                        ApplyBorder(change, cells, change.Boundary, change.IsHorizontal ? "lnT" : "lnL");
                    }
                }
                foreach ((int row, int column) in Texts) {
                    ApplyText(cells[row][column], LegacyPptWriter.TableCellForWrite(_table, row, column).Child(A, "txBody"));
                }
                return Bounds is not { } bounds || TryApplyBounds(frame, columns, rows, bounds);
            }

            private static bool TryApplyBounds(XElement frame, XElement[] columns, XElement[] rows, LegacyPptBounds bounds) {
                XElement? transform = frame.Element(PresentationNamespace + "xfrm");
                XElement? offset = transform?.Element(DrawingNamespace + "off"), extent = transform?.Element(DrawingNamespace + "ext");
                if (offset == null || extent == null) return false;
                offset.SetAttributeValue("x", Format(ToEmus(bounds.Left)));
                offset.SetAttributeValue("y", Format(ToEmus(bounds.Top)));
                long width = ToEmus(bounds.Width), height = ToEmus(bounds.Height);
                extent.SetAttributeValue("cx", Format(width));
                extent.SetAttributeValue("cy", Format(height));
                return TryStretch(columns, "w", width) && TryStretch(rows, "h", height);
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
                if (change.ChangesAnchor) properties.SetAttributeValue("anchor", current.Attribute("anchor") ?? "t");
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
                SetBorder(cells[row][column], name, change.Border);
                // The sides of a merged cell can also be stated by the cell it starts with.
                int firstRow = row, firstColumn = column;
                while (firstColumn > 0 && IsSet(cells[row][firstColumn], "hMerge")) firstColumn--;
                while (firstRow > 0 && IsSet(cells[firstRow][column], "vMerge")) firstRow--;
                if (firstRow != row || firstColumn != column) SetBorder(cells[firstRow][firstColumn], name, change.Border);
            }

            private static bool IsSet(XElement cell, string attribute) => OfficeXmlViewValues.ParseBoolean((string?)cell.Attribute(attribute)) == true;

            private static void SetBorder(XElement cell, string name, OfficeBorderSide? border) {
                XElement properties = Properties(cell);
                properties.Elements(DrawingNamespace + name).Remove();
                var line = new XElement(DrawingNamespace + name);
                if (border is not { IsVisible: true } side) {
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
                    new XAttribute("cap", "flat"), new XAttribute("cmpd", isDouble ? "dbl" : "sng"), new XAttribute("algn", "ctr"),
                    new XElement(DrawingNamespace + "solidFill", color),
                    new XElement(DrawingNamespace + "prstDash", new XAttribute("val", side.DashStyle switch {
                        OfficeStrokeDashStyle.Solid => "solid",
                        OfficeStrokeDashStyle.Dot => "sysDot",
                        OfficeStrokeDashStyle.DashDot => "dashDot",
                        OfficeStrokeDashStyle.DashDotDot => "lgDashDotDot",
                        _ => "dash"
                    })));
                InsertOrdered(properties, line);
            }

            private static void ApplyText(XElement cell, OfficeXmlNode current) {
                XElement? body = cell.Element(DrawingNamespace + "txBody");
                if (body == null) {
                    cell.AddFirst(body = new XElement(DrawingNamespace + "txBody", new XElement(DrawingNamespace + "bodyPr"), new XElement(DrawingNamespace + "lstStyle")));
                }
                body.Elements(DrawingNamespace + "p").Remove();
                foreach (OfficeXmlNode paragraph in current.Children(A, "p")) {
                    XElement copy = ToElement(paragraph);
                    // Links and picture bullets are in the binary text; here they would refer to parts the copy does not have.
                    copy.Descendants().Where(element => element.Name == DrawingNamespace + "hlinkClick" || element.Name == DrawingNamespace + "hlinkMouseOver"
                        || element.Name == DrawingNamespace + "buBlip").Remove();
                    body.Add(copy);
                }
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
            return BuildRecord(container.Version, container.Instance, container.Type, Concat(container.Children.Select(child =>
                child.Type is OfficeArtFopt or OfficeArtTertiaryFopt
                    ? LegacyPptWriter.RewriteComplexProperty(child, OfficeCopy, package => TryRewriteTableCopy(package, edit, out byte[]? changed) ? changed : null)
                    : child.CopyRecordBytes())));
        }

        private static bool TryRewriteTableCopy(byte[] package, TableCopyEdit edit, out byte[]? changed) {
            changed = null;
            if (package.Length > MaximumOfficeCopyBytes) return false;
            OfficeArchiveSafety.ZipCentralDirectoryScanResult directory = OfficeArchiveSafety.ScanZipCentralDirectory(package, entryLimit: 64);
            if (!directory.IsValid || directory.LimitExceeded) return false;
            try {
                using var target = new MemoryStream();
                using (var source = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read))
                using (var archive = new ZipArchive(target, ZipArchiveMode.Create, leaveOpen: true)) {
                    if (source.GetEntry(OfficeCopyFrame) is not { Length: <= MaximumOfficeCopyBytes }) return false;
                    long copied = 0;
                    foreach (ZipArchiveEntry entry in source.Entries) {
                        if ((copied += entry.Length) > MaximumOfficeCopyBytes * 4L) return false;
                        ZipArchiveEntry copy = archive.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                        copy.LastWriteTime = entry.LastWriteTime;
                        using Stream input = entry.Open();
                        using Stream output = copy.Open();
                        if (entry.FullName != OfficeCopyFrame) {
                            input.CopyTo(output);
                            continue;
                        }
                        XDocument document = PowerPointXmlReader.LoadPackagePartXml(input, LoadOptions.PreserveWhitespace, MaximumOfficeCopyBytes);
                        if (document.Root == null || !edit.TryApply(document.Root)) return false;
                        var settings = new XmlWriterSettings { Encoding = new System.Text.UTF8Encoding(false) };
                        using XmlWriter writer = XmlWriter.Create(output, settings);
                        document.Save(writer);
                    }
                }
                changed = target.ToArray();
                return true;
            } catch (Exception exception) when (exception is InvalidDataException or IOException or XmlException or NotSupportedException) {
                return false;
            }
        }
    }
}
