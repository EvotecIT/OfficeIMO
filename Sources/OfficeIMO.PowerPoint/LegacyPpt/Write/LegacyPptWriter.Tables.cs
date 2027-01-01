using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using System.Text;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        private const ushort TablePropertiesIdForWrite = 0x039F;
        private const ushort TableRowPropertiesIdForWrite = 0x03A0;

        /// <summary>
        /// Checks a table against the presentation the picture-bullet catalog was read from, or against the document as
        /// it is now when the catalog has no presentation.
        /// </summary>
        internal static bool TryReadTableForWrite(PowerPointTable table,
            LegacyPptWriterFontCatalog fonts,
            LegacyPptWriterPictureBulletCatalog pictureBullets,
            out string? reason) {
            ArgumentNullException.ThrowIfNull(pictureBullets);
            return TryReadTableForWrite(pictureBullets.View, table, fonts,
                pictureBullets, out reason);
        }

        /// <summary>Checks a table against the presentation captured for the write.</summary>
        internal static bool TryReadTableForWrite(LegacyPptPackageView? view,
            PowerPointTable table,
            LegacyPptWriterFontCatalog fonts,
            LegacyPptWriterPictureBulletCatalog pictureBullets,
            out string? reason) {
            ArgumentNullException.ThrowIfNull(table);
            ArgumentNullException.ThrowIfNull(fonts);
            ArgumentNullException.ThrowIfNull(pictureBullets);
            if (!TryReadShapeFormatting(table, out _, out reason)) return false;
            if (!TryReadTableGrid(table, out TableGrid? grid, out reason)) return false;
            OfficeXmlNode tableElement = TableElementForWrite(ResolveShapeForWrite(view, table));
            foreach (TableGridCell cell in grid!.Cells) {
                if (!TryBuildTableCellContent(tableElement, table, cell, fonts, pictureBullets, out _, out reason)) return false;
                if (!CanWriteTableBorder(cell.Borders.Left)
                    || !CanWriteTableBorder(cell.Borders.Top)
                    || !CanWriteTableBorder(cell.Borders.Right)
                    || !CanWriteTableBorder(cell.Borders.Bottom)
                    || HasVisibleDiagonal(cell)) {
                    reason = "A binary table keeps double borders only in their closest form, and has no diagonal borders.";
                    return false;
                }
            }
            foreach (TableGridEdge edge in grid.Edges) {
                if (CanShareTableGridEdge(edge.First, edge.Second)) continue;
                reason = "The cells on the two sides of a shared " + (edge.IsHorizontal ? "horizontal" : "vertical")
                    + " edge have different borders, and a binary table keeps only one of them.";
                return false;
            }
            reason = null;
            return true;
        }

        /// <summary>
        /// Whether a full rewrite writes the table natively. A save that accepted loss keeps the table editable and gives its
        /// text and borders the closest form the format has; only a table without a regular grid, with lines across its cells
        /// or with text that has no simpler form is left for a picture.
        /// </summary>
        internal static bool WritesNativeTable(PowerPointTable table, LegacyPptWriterFontCatalog fonts,
            LegacyPptWriterPictureBulletCatalog pictureBullets) =>
            TryReadTableForWrite(table, fonts, pictureBullets, out _)
            || OmitsLoss && TryReadTableGrid(table, out TableGrid? grid, out _) && !grid!.Cells.Any(HasVisibleDiagonal)
                && HasWritableText(table, grid, fonts, pictureBullets);

        private static bool HasWritableText(PowerPointTable table, TableGrid grid, LegacyPptWriterFontCatalog fonts,
            LegacyPptWriterPictureBulletCatalog pictureBullets) {
            OfficeXmlNode tableElement = TableElementForWrite(ResolveShapeForWrite(pictureBullets.View, table));
            return grid.Cells.All(cell => TryBuildTableCellContentOmittingLoss(tableElement, table, cell, fonts, pictureBullets, out _, out _));
        }

        private static bool HasVisibleDiagonal(TableGridCell cell) =>
            cell.Borders.DiagonalDown?.IsVisible == true || cell.Borders.DiagonalUp?.IsVisible == true;

        private static int CountTableDrawingShapes(PowerPointTable table) =>
            TryReadTableGrid(table, out TableGrid? grid, out string? reason)
                ? checked(1 + grid!.Cells.Count + grid.Edges.Count)
                : throw new NotSupportedException(reason);

        private static byte[] BuildTableRecord(PowerPointTable table,
            ref uint nextShapeId,
            LegacyPptWriterInteractionCatalog interactionCatalog,
            LegacyPptWriterAnimationCatalog animationCatalog,
            LegacyPptWriterShapeContext shapeContext,
            LegacyPptWriterFontCatalog fonts,
            LegacyPptWriterPictureBulletCatalog? pictureBullets) =>
            BuildTableRecord(pictureBullets?.View, table, ref nextShapeId,
                interactionCatalog, animationCatalog, shapeContext, fonts,
                pictureBullets);

        private static byte[] BuildTableRecord(LegacyPptPackageView? view,
            PowerPointTable table,
            ref uint nextShapeId,
            LegacyPptWriterInteractionCatalog interactionCatalog,
            LegacyPptWriterAnimationCatalog animationCatalog,
            LegacyPptWriterShapeContext shapeContext,
            LegacyPptWriterFontCatalog fonts,
            LegacyPptWriterPictureBulletCatalog? pictureBullets) {
            LegacyPptWriterPictureBulletCatalog bullets = pictureBullets
                ?? LegacyPptWriterPictureBulletCatalog.Empty;
            if (!TryReadTableForWrite(view, table, fonts, bullets,
                    out string? reason)) {
                OmitOrRefuse(PptFeature.Tables, "ppt-write-table", reason);
            }
            if (!TryReadTableGrid(table, out TableGrid? readGrid, out reason)) {
                throw new NotSupportedException(reason);
            }
            TableGrid grid = readGrid!;
            OfficeXmlNode frame = ResolveShapeForWrite(view, table);
            OfficeXmlNode tableElement = TableElementForWrite(frame);
            int tableWidth = grid.ColumnLefts[grid.ColumnLefts.Length - 1];
            int tableHeight = grid.RowTops[grid.RowTops.Length - 1];

            uint groupShapeId = nextShapeId++;
            var descriptorChildren = new List<byte[]> {
                BuildTableCoordinateRecord(tableWidth, tableHeight),
                BuildTableGroupFsp(frame, groupShapeId),
                BuildTablePrimaryPropertiesRecord(table),
                BuildTablePropertiesRecord(grid.RowHeights),
                BuildAnchor(table)
            };
            LegacyPptWriterShapeInteractions interactions =
                interactionCatalog.Get(table);
            byte[]? clientData = BuildClientData(table,
                interactions.ShapeInteractions, animationCatalog.Get(table),
                shapeContext, additionalRecord:
                    BuildTableStyleProgrammableTagsRecord(table));
            if (clientData != null) descriptorChildren.Add(clientData);

            var children = new List<byte[]>(1 + grid.Cells.Count + grid.Edges.Count) {
                BuildContainer(OfficeArtSpContainer, instance: 0,
                    descriptorChildren)
            };
            foreach (TableGridCell cell in grid.Cells) {
                children.Add(BuildTableCellRecord(tableElement, table, grid, cell, nextShapeId++, interactionCatalog, fonts, bullets));
            }
            foreach (TableGridEdge edge in grid.Edges) {
                children.Add(BuildTableGridLineRecord(nextShapeId++, edge));
            }
            return BuildContainer(OfficeArtSpgrContainer, instance: 0,
                children);
        }

        private static byte[] BuildTableCoordinateRecord(int width,
            int height) {
            var payload = new byte[16];
            WriteInt32(payload, 8, width);
            WriteInt32(payload, 12, height);
            return BuildRecord(version: 1, instance: 0,
                OfficeArtFspgr, payload);
        }

        private static byte[] BuildTablePropertiesRecord(
            IReadOnlyList<int> rowHeights) {
            var properties = new List<LegacyPptWriterFoptProperty>();
            properties.Add(new LegacyPptWriterFoptProperty(
                TablePropertiesIdForWrite, 1U));
            byte[] rows = BuildTableRowHeights(rowHeights);
            properties.Add(new LegacyPptWriterFoptProperty(
                unchecked((ushort)(0x8000 | TableRowPropertiesIdForWrite)),
                checked((uint)rows.Length), rows));
            return BuildFoptRecord(properties, OfficeArtTertiaryFopt);
        }

        internal static byte[] BuildTableRowHeights(IReadOnlyList<int> rowHeights) {
            var rows = new byte[checked(6 + rowHeights.Count * 4)];
            WriteUInt16(rows, 0, checked((ushort)rowHeights.Count));
            WriteUInt16(rows, 2, checked((ushort)rowHeights.Count));
            WriteUInt16(rows, 4, 4);
            for (int index = 0; index < rowHeights.Count; index++) {
                WriteInt32(rows, 6 + index * 4, rowHeights[index]);
            }
            return rows;
        }

        /// <summary>Gives a copied shape a text identifier of its own.</summary>
        internal static byte[] ReplaceTextId(LegacyPptRecord record, uint textId) {
            List<LegacyPptWriterFoptProperty> properties = ReadFoptProperties(record).ToList();
            int index = properties.FindIndex(static property => property.PropertyId == 0x0080);
            if (index >= 0) properties[index] = new LegacyPptWriterFoptProperty(0x0080, textId);
            return BuildFoptRecord(properties, record.Type);
        }

        private static byte[] BuildTableStyleProgrammableTagsRecord(
            PowerPointTable table) {
            byte flags = 0;
            if (table.FirstRow) flags |= 1 << 0;
            if (table.LastRow) flags |= 1 << 1;
            if (table.FirstColumn) flags |= 1 << 2;
            if (table.LastColumn) flags |= 1 << 3;
            if (table.BandedRows) flags |= 1 << 4;
            if (table.BandedColumns) flags |= 1 << 5;
            byte[] tagName = BuildRecord(version: 0, instance: 0,
                RecordCString,
                Encoding.Unicode.GetBytes(
                    LegacyPptTableMetadata.TagName));
            byte[] data = BuildRecord(version: 0, instance: 0,
                RecordBinaryTagDataBlob, new byte[] {
                    LegacyPptTableMetadata.Version, flags
                });
            byte[] tag = BuildContainer(RecordProgBinaryTag, instance: 0,
                new[] { tagName, data });
            return BuildContainer(RecordProgTags, instance: 0,
                new[] { tag });
        }

        private static byte[] BuildTablePrimaryPropertiesRecord(
            PowerPointTable table) {
            var properties = new List<LegacyPptWriterFoptProperty>();
            AddShapeFormattingProperties(properties, table);
            properties.Add(new LegacyPptWriterFoptProperty(0x007F,
                0x01000100U));
            return BuildFoptRecord(properties);
        }

        private static byte[] BuildTableGroupFsp(OfficeXmlNode frame,
            uint shapeId) {
            var payload = new byte[8];
            WriteUInt32(payload, 0, shapeId);
            uint flags = 0x00000201U;
            if (frame.Parent.Is(P, "grpSp")) {
                flags |= 1U << 1;
            }
            WriteUInt32(payload, 4, flags);
            return BuildRecord(version: 2, instance: 0,
                OfficeArtFsp, payload);
        }

        private static byte[] BuildTableCellRecord(OfficeXmlNode tableElement,
            PowerPointTable table, TableGrid grid, TableGridCell cell,
            uint shapeId,
            LegacyPptWriterInteractionCatalog interactionCatalog,
            LegacyPptWriterFontCatalog fonts,
            LegacyPptWriterPictureBulletCatalog pictureBullets) {
            LegacyPptWriterTextBoxContent textContent = BuildTableCellContentOmittingLoss(tableElement, table, cell, fonts, pictureBullets);
            int left = grid.ColumnLefts[cell.Column], top = grid.RowTops[cell.Row];
            var children = new List<byte[]> {
                BuildTableCellFsp(shapeId),
                BuildTableCellFoptRecord(table, cell, shapeId),
                BuildTableCellAnchor(left, top, grid.ColumnLefts[cell.EndColumn] - left, grid.RowTops[cell.EndRow] - top)
            };
            if (textContent.Style9Record != null) {
                children.Add(BuildContainer(OfficeArtClientData, instance: 0,
                    new[] { BuildShapePpt9ProgrammableTagsRecord(
                        textContent.Style9Record) }));
            }
            LegacyPptWriterShapeInteractions interactions =
                interactionCatalog.Get(table, cell.Row, cell.Column);
            children.Add(BuildTextBox((uint)LegacyPptTextType.Other,
                interactions.TextInteractions, textContent));
            return BuildContainer(OfficeArtSpContainer, instance: 0,
                children);
        }

        // The a:tbl of a table's p:graphicFrame, or none.
        internal static OfficeXmlNode TableElementForWrite(OfficeXmlNode frame) =>
            frame.Child(A, "graphic").Path(A, "graphicData", "tbl");

        // The cell at a row and column of a:tbl, counted as the table wrapper counts them, or none.
        internal static OfficeXmlNode TableCellForWrite(OfficeXmlNode tableElement,
            int row, int column) {
            OfficeXmlNode rowElement = NthChildForWrite(tableElement, "tr", row);
            return NthChildForWrite(rowElement, "tc", column);
        }

        private static OfficeXmlNode NthChildForWrite(OfficeXmlNode parent,
            string localName, int index) {
            int position = 0;
            foreach (OfficeXmlNode child in parent.Children(A, localName)) {
                if (position++ == index) return child;
            }
            return default;
        }

        private static byte[] BuildTableCellFsp(uint shapeId) {
            var payload = new byte[8];
            WriteUInt32(payload, 0, shapeId);
            WriteUInt32(payload, 4, 0x00000A02U);
            return BuildRecord(version: 2, instance: 1,
                OfficeArtFsp, payload);
        }

        private static byte[] BuildTableCellFoptRecord(PowerPointTable table, TableGridCell cell, uint shapeId) =>
            BuildFoptRecord(ReadTableCellProperties(table, cell, shapeId));

        private static List<LegacyPptWriterFoptProperty> ReadTableCellProperties(
            PowerPointTable table, TableGridCell cell, uint shapeId) {
            OfficeXmlNode cellProperties = cell.Cell.Element.Child(A, "tcPr");
            var properties = new List<LegacyPptWriterFoptProperty> {
                new(0x0080, shapeId),
                new(0x0081, CellMargin(cellProperties, "marL", 91440)),
                new(0x0082, CellMargin(cellProperties, "marT", 45720)),
                new(0x0083, CellMargin(cellProperties, "marR", 91440)),
                new(0x0084, CellMargin(cellProperties, "marB", 45720)),
                new(0x0085, 0U),
                new(0x0087, (cellProperties.Attribute("anchor") switch { "ctr" => 1U, "b" => 2U, _ => 0U })
                    + (cellProperties.Bool("anchorCtr") == true ? 3U : 0U))
            };
            if (cellProperties.Attribute("vert") is "vert" or "vert270") {
                properties.Add(new(0x0088, cellProperties.Attribute("vert") == "vert" ? 1U : 2U));
            }
            properties.Add(new(0x00BF, 0x00040004U));
            if (!TryReadGradientFill(cellProperties.Child(A, "gradFill"), stop => PowerPointSlideImageRenderer
                    .ResolveTableColorForBinary(table, stop), out IReadOnlyList<LegacyPptWriterFoptProperty> fill)) {
                OfficeColor color = PowerPointSlideImageRenderer
                    .ResolveTableCellFillColorForBinary(table, cell.Row, cell.Column);
                var solid = new List<LegacyPptWriterFoptProperty> { new(0x0180, 0U), new(0x0181, OfficeArtPaintWriter.PackColor(color)) };
                if (color.A is > 0 and < 255) solid.Add(new(0x0182, OfficeArtPaintWriter.PackOpacity(color.A)));
                solid.Add(new(0x0183, OfficeArtPaintWriter.PackColor(color)));
                solid.Add(new(0x01BF, cell.Cell.NoFill || color.A == 0 ? 0x00100000U : 0x00100010U));
                fill = solid;
            }
            properties.AddRange(fill);
            properties.Add(new(0x01D6, 1U));
            properties.Add(new(0x01FF, 0x00090000U));
            return properties;
        }

        private static uint CellMargin(OfficeXmlNode cellProperties, string name, int defaultEmus) =>
            (uint)Math.Max(0, cellProperties.Int(name) ?? defaultEmus);

        private static byte[] BuildTableGridLineRecord(uint shapeId, TableGridEdge edge) =>
            BuildTableGridLineRecord(shapeId, edge.Shared, edge.Left, edge.Top,
                edge.IsHorizontal ? edge.Length : 0, edge.IsHorizontal ? 0 : edge.Length);

        internal static byte[] BuildTableGridLineRecord(uint shapeId, OfficeBorderSide? border, int left, int top, int width, int height) =>
            BuildContainer(OfficeArtSpContainer, instance: 0,
                new[] {
                    BuildTableLineFsp(shapeId),
                    BuildFoptRecord(ReadTableLineProperties(border)),
                    BuildTableCellAnchor(left, top, width, height)
                });

        private static List<LegacyPptWriterFoptProperty> ReadTableLineProperties(OfficeBorderSide? border) {
            OfficeBorderSide side = border
                ?? new OfficeBorderSide(OfficeColor.Black, OfficeLength.Points(0D));
            bool isDouble = side.LineKind == OfficeBorderLineKind.Double;
            var properties = new List<LegacyPptWriterFoptProperty> {
                new(0x0144, 4U),
                new(0x01C0, OfficeArtPaintWriter.PackColor(side.Color))
            };
            if (side.IsVisible && side.Color.A < 255) properties.Add(new(0x01C1, OfficeArtPaintWriter.PackOpacity(side.Color.A)));
            // A double line has the width of both strokes and the gap between them.
            properties.Add(new(0x01CB, checked((uint)Math.Round(
                side.Width.ToPoints() * (isDouble ? 3D : 1D) * 12700D,
                MidpointRounding.AwayFromZero))));
            if (isDouble) properties.Add(new(0x01CD, 1U));
            if (side.IsVisible && side.DashStyle != OfficeStrokeDashStyle.Solid) {
                properties.Add(new(0x01CE, OfficeArtPaintWriter.DashNumber(PowerPointStrokeDash.ToToken(side.DashStyle)) ?? 0U));
            }
            properties.Add(new(0x01FF, side.IsVisible
                ? 0x000A0008U
                : 0x00080000U));
            properties.Add(new(0x023F, 0x00020000U));
            properties.Add(new(0x02BF, 0x00080000U));
            return properties;
        }

        private static bool CanWriteTableBorder(OfficeBorderSide? border) =>
            !border.HasValue || !border.Value.IsVisible
            || border.Value.LineKind == OfficeBorderLineKind.Single;

        private static bool CanShareTableGridEdge(
            OfficeBorderSide? first, OfficeBorderSide? second) {
            bool firstVisible = first?.IsVisible == true;
            bool secondVisible = second?.IsVisible == true;
            if (!firstVisible && !secondVisible) return true;
            // A wider line covers a narrower one of the same color, so a style's heading can have a thicker lower line.
            return firstVisible && secondVisible && first!.Value.Color == second!.Value.Color && first.Value.DashStyle == second.Value.DashStyle;
        }

        private static byte[] BuildTableLineFsp(uint shapeId) {
            var payload = new byte[8];
            WriteUInt32(payload, 0, shapeId);
            WriteUInt32(payload, 4, 0x00000A02U);
            return BuildRecord(version: 2, instance: 20,
                OfficeArtFsp, payload);
        }

        private static byte[] BuildTableCellAnchor(int left, int top,
            int width, int height) {
            var payload = new byte[16];
            WriteInt32(payload, 0, left);
            WriteInt32(payload, 4, top);
            WriteInt32(payload, 8, checked(left + width));
            WriteInt32(payload, 12, checked(top + height));
            return BuildRecord(version: 0, instance: 0,
                OfficeArtChildAnchor, payload);
        }
    }
}
