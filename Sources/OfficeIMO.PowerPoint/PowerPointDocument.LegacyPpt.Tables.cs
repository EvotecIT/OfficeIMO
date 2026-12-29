using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private static PowerPointTable ProjectLegacyTable(PowerPointSlide slide, LegacyPptShape source,
            IReadOnlyDictionary<uint, PowerPointPartRef> slidePartsByLegacyId, LegacyPptSoundProjectionContext soundContext) {
            PowerPointPartRef part = slide.PartRef;
            const int p = LegacyPptXml.P;
            OfficeXmlNode tree = part.Root.Child(p, "cSld").Child(p, "spTree");
            if (tree.IsNone) throw new InvalidDataException("The projected slide has no shape tree.");
            uint shapeId = tree.ContentDescendants(p, "cNvPr").Select(node => node.UInt32Attribute("id") ?? 0U)
                .DefaultIfEmpty(1U).Max() + 1U;
            OfficeXmlNode frame = CreateLegacyTableFrameElement(tree, part, source, shapeId, slidePartsByLegacyId, soundContext);
            frame = InsertLegacyDrawing(tree, frame);
            slide.ReserveShapeIdsThrough(shapeId + 1U);
            part.MarkEdited();
            return (PowerPointTable)PowerPointSlide.WrapPartShape(frame, part)!;
        }

        private static OfficeXmlNode InsertLegacyDrawing(OfficeXmlNode tree, OfficeXmlNode frame) =>
            tree.InsertBefore(frame, PowerPointSlide.FindTerminalExtension(tree, LegacyPptXml.P));

        private static OfficeXmlNode CreateLegacyTableFrameElement(OfficeXmlNode parent,
            PowerPointPartRef ownerPart, LegacyPptShape source, uint shapeId,
            IReadOnlyDictionary<uint, PowerPointPartRef>? slidePartsByLegacyId,
            LegacyPptSoundProjectionContext? soundContext, ICollection<LegacyPptDeferredProjection>? deferredInteractions = null) {
            LegacyPptTable tableSource = source.Table
                ?? throw new ArgumentException("The source shape is not a native binary table.", nameof(source));
            long width = Math.Max(1L, ToEmus(source.Bounds.Width));
            long height = Math.Max(1L, ToEmus(source.Bounds.Height));
            long[] columnWidths = ScaleLegacyTableDimensions(tableSource.ColumnWidths, width);
            long[] rowHeights = ScaleLegacyTableDimensions(tableSource.RowHeights, height);

            OfficeXmlNode frame = parent.CreateElement(LegacyPptXml.P, "graphicFrame");
            OfficeXmlNode nonVisual = frame.AddP("nvGraphicFramePr");
            nonVisual.AddP("cNvPr").Set("id", (long)shapeId).Set("name", $"Binary Table {shapeId - 1U}");
            nonVisual.AddP("cNvGraphicFramePr");
            nonVisual.AddP("nvPr");
            OfficeXmlNode transform = frame.AddP("xfrm");
            transform.AddA("off").Set("x", ToEmus(source.Bounds.Left)).Set("y", ToEmus(source.Bounds.Top));
            transform.AddA("ext").Set("cx", width).Set("cy", height);
            OfficeXmlNode tableNode = frame.AddA("graphic").AddA("graphicData")
                .Set("uri", "http://schemas.openxmlformats.org/drawingml/2006/table").AddA("tbl");
            tableNode.AddA("tblPr");
            OfficeXmlNode grid = tableNode.AddA("tblGrid");
            foreach (long columnWidth in columnWidths) grid.AddA("gridCol").Set("w", columnWidth);
            for (int row = 0; row < tableSource.Rows; row++) {
                OfficeXmlNode tableRow = tableNode.AddA("tr").Set("h", rowHeights[row]);
                for (int column = 0; column < tableSource.Columns; column++) {
                    OfficeXmlNode cell = tableRow.AddA("tc");
                    OfficeXmlNode body = cell.AddA("txBody");
                    body.AddA("bodyPr");
                    body.AddA("lstStyle");
                    OfficeXmlNode paragraph = body.AddA("p");
                    OfficeXmlNode run = paragraph.AddA("r");
                    run.AddA("rPr").Set("lang", PowerPointTableTextDefaults.Language);
                    run.AddA("t").SetInnerText(string.Empty);
                    paragraph.AddA("endParaRPr").Set("lang", PowerPointTableTextDefaults.Language);
                    cell.AddA("tcPr");
                }
            }

            var table = (PowerPointTable)PowerPointSlide.WrapPartShape(frame, ownerPart)!;
            table.FirstRow = tableSource.FirstRow;
            table.LastRow = tableSource.LastRow;
            table.FirstColumn = tableSource.FirstColumn;
            table.LastColumn = tableSource.LastColumn;
            table.BandedRows = tableSource.BandedRows;
            table.BandedColumns = tableSource.BandedColumns;
            table.StyleId = null;

            for (int index = 0; index < columnWidths.Length; index++) {
                table.Columns[index].Width= global::OfficeIMO.OfficeLength.Emus(columnWidths[index]);
            }
            for (int index = 0; index < rowHeights.Length; index++) {
                table.Rows[index].Height= global::OfficeIMO.OfficeLength.Emus(rowHeights[index]);
            }

            foreach (LegacyPptTableCell sourceCell in tableSource.Cells) {
                PowerPointTableCell targetCell = table.GetCell(
                    sourceCell.Row, sourceCell.Column);
                bool deferTextInteractions =
                    ShouldDeferLegacyTextInteractions(
                        sourceCell.SourceShape.TextBody,
                        slidePartsByLegacyId, deferredInteractions);
                WriteLegacyTableTextBody(targetCell.Element, ownerPart, sourceCell.SourceShape,
                    slidePartsByLegacyId, soundContext, suppressInteractions: deferTextInteractions);
                if (deferTextInteractions) {
                    deferredInteractions!.Add(new LegacyPptDeferredProjection(projectedSlides => {
                        WriteLegacyTableTextBody(targetCell.Element, ownerPart, sourceCell.SourceShape, projectedSlides, soundContext);
                        ownerPart.MarkEdited();
                    }));
                }
                if (!tableSource.HasExplicitGridLines
                    && sourceCell.SourceShape.LineColor != null) {
                    targetCell.BorderColor = OfficeColor.Parse(sourceCell.SourceShape.LineColor);
                } else {
                    ApplyLegacyTableBorder(targetCell,
                        PowerPointTableCellBorders.Left, sourceCell.LeftBorder);
                    ApplyLegacyTableBorder(targetCell,
                        PowerPointTableCellBorders.Top, sourceCell.TopBorder);
                    ApplyLegacyTableBorder(targetCell,
                        PowerPointTableCellBorders.Right, sourceCell.RightBorder);
                    ApplyLegacyTableBorder(targetCell,
                        PowerPointTableCellBorders.Bottom, sourceCell.BottomBorder);
                }
                OfficeXmlNode cellProperties = targetCell.Element.GetOrAddChild(LegacyPptXml.A, "tcPr", ATableCellView.Order);
                ApplyLegacyShapeFill(ownerPart, cellProperties, sourceCell.SourceShape);
                // A pattern shows as its first color.
                if (sourceCell.SourceShape is { FillColor: { } color, Style: { FillEnabled: not false } style } && !targetCell.NoFill
                    && !cellProperties.Children().ToList().Any(child => child.LocalName is "solidFill" or "gradFill" or "blipFill")) {
                    SetLegacyShapeFill(cellProperties, CreateLegacySolidFill(cellProperties, color, style.FillOpacity));
                }
                ApplyLegacyTableTextFrame(cellProperties, sourceCell.SourceShape.TextFrame);
            }
            foreach (LegacyPptTableCell sourceCell in tableSource.Cells.Where(
                         cell => cell.RowSpan > 1 || cell.ColumnSpan > 1)) {
                table.MergeCells(sourceCell.Row, sourceCell.Column,
                    sourceCell.Row + sourceCell.RowSpan - 1,
                    sourceCell.Column + sourceCell.ColumnSpan - 1);
            }
            return frame;
        }

        private static void ApplyLegacyTableBorder(
            PowerPointTableCell cell, PowerPointTableCellBorders side,
            LegacyPptTableBorder? border) {
            if (!border.HasValue || !border.Value.IsVisible) {
                ApplyInvisibleLegacyTableBorder(cell, side);
                return;
            }
            LegacyPptTableBorder value = border.Value;
            cell.SetBorders(side, OfficeColor.Parse(value.Color), global::OfficeIMO.OfficeLength.Points(ToDrawingBorderPoints(value.WidthPoints)), dash: null, shared: false);
            if (value.Style == null) return;
            OfficeXmlNode line = cell.Element.Child(LegacyPptXml.A, "tcPr").Child(LegacyPptXml.A, LegacyTableBorderName(side));
            if (value.Style.LineOpacity is < 1D) {
                SetLegacyOutlineFill(line, CreateLegacySolidFill(line, value.Color, value.Style.LineOpacity));
            }
            if (value.Style.LineDashing is > 0U) ApplyLegacyLineDash(line, value.Style.LineDashing);
            if (value.Style.LineStyle == 1U) line.Set("cmpd", "dbl");
        }

        // A table cell keeps its margins, anchor and direction in its own properties, not in those of its text.
        private static void ApplyLegacyTableTextFrame(OfficeXmlNode properties, LegacyPptTextFrameProperties? frame) {
            if (frame == null) return;
            if (frame.AutoTextMargin != true) {
                properties.Set("marL", NotDefault(frame.LeftInsetEmus, 91440));
                properties.Set("marR", NotDefault(frame.RightInsetEmus, 91440));
                properties.Set("marT", NotDefault(frame.TopInsetEmus, 45720));
                properties.Set("marB", NotDefault(frame.BottomInsetEmus, 45720));
            }
            if (frame.TextFlow is 1U or 2U or 3U or 5U) properties.Set("vert", frame.TextFlow == 2U ? "vert270" : "vert");
            if (frame.AnchorMode is 1U or 4U) properties.Set("anchor", "ctr");
            else if (frame.AnchorMode is 2U or 5U or 7U or 9U) properties.Set("anchor", "b");
            if (frame.AnchorMode is 3U or 4U or 5U or 8U or 9U) properties.Set("anchorCtr", true);

            static int? NotDefault(int? value, int defaultValue) => value == defaultValue ? null : value;
        }

        // DrawingML line widths run from 0 to 1584 points; a damaged record's width is kept inside that range.
        private static double ToDrawingBorderPoints(double widthPoints) =>
            double.IsNaN(widthPoints) || widthPoints < 0D ? 0D : Math.Min(widthPoints, 1584D);

        private static void ApplyInvisibleLegacyTableBorder(PowerPointTableCell cell, PowerPointTableCellBorders side) {
            const int a = LegacyPptXml.A;
            OfficeXmlNode properties = cell.Element.GetOrAddChild(a, "tcPr", ATableCellView.Order);
            OfficeXmlNode border = properties.SetChild(a, LegacyTableBorderName(side), ATableCellPropertiesView.Order);
            border.AddA("noFill");
        }

        private static string LegacyTableBorderName(PowerPointTableCellBorders side) => side switch {
            PowerPointTableCellBorders.Left => "lnL",
            PowerPointTableCellBorders.Top => "lnT",
            PowerPointTableCellBorders.Right => "lnR",
            PowerPointTableCellBorders.Bottom => "lnB",
            _ => throw new ArgumentOutOfRangeException(nameof(side))
        };

        private static void WriteLegacyTableTextBody(OfficeXmlNode cell, PowerPointPartRef ownerPart, LegacyPptShape source,
            IReadOnlyDictionary<uint, PowerPointPartRef>? slidePartsByLegacyId,
            LegacyPptSoundProjectionContext? soundContext, bool suppressInteractions = false) {
            const int a = LegacyPptXml.A;
            OfficeXmlNode body = cell.CreateElement(a, "txBody");
            LegacyPptTextProjection.InteractionProjector? project = suppressInteractions ? null
                : (interaction, run) => ProjectLegacyInteraction(ownerPart, interaction, run,
                    slidePartsByLegacyId: slidePartsByLegacyId, soundContext: soundContext);
            LegacyPptTextProjection.WriteTextBody(body, source.TextBody, frame: null, project,
                bullet => ProjectLegacyPictureBullet(ownerPart, bullet));
            OfficeXmlNode bodyProperties = body.Child(a, "bodyPr");
            LegacyPptTextProjection.ApplyTextFrame(bodyProperties, source.TextFrame);
            // The cell states these itself.
            foreach (string name in new[] { "lIns", "tIns", "rIns", "bIns", "vert", "anchor", "anchorCtr" }) bodyProperties.RemoveAttribute(name);
            PowerPointLayoutNativeText.Replace(cell, a, "txBody", body, ATableCellView.Order);
        }

        private static long[] ScaleLegacyTableDimensions(
            IReadOnlyList<int> source, long targetTotal) {
            long sourceTotal = source.Sum(value => (long)value);
            if (source.Count == 0 || sourceTotal <= 0L) {
                throw new InvalidDataException(
                    "A native binary table has an invalid grid definition.");
            }
            var result = new long[source.Count];
            long assigned = 0L;
            for (int index = 0; index < source.Count; index++) {
                long value = index == source.Count - 1
                    ? targetTotal - assigned
                    : Math.Max(1L, checked((long)Math.Round(
                        source[index] / (double)sourceTotal * targetTotal,
                        MidpointRounding.AwayFromZero)));
                result[index] = value;
                assigned = checked(assigned + value);
            }
            int lastIndex = result.Length - 1;
            if (result[lastIndex] <= 0L) {
                result[lastIndex] = 1L;
                result[0] = Math.Max(1L, result[0] - 1L);
            }
            return result;
        }
    }
}
