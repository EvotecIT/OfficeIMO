using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {

        private void WriteConnectorShapeElement(XmlWriter writer, string ns, VisioConnector connector, IReadOnlyDictionary<string, string> persistedIds, IReadOnlyList<PackageMasterEntry> packageMasters, IReadOnlyDictionary<string, int> layerIndexes) {
            writer.WriteStartElement("Shape", ns);
            writer.WriteAttributeString("ID", GetPersistedId(persistedIds, connector.Id));
            VisioMaster? effectiveMaster = ResolveEffectiveMaster(connector);
            bool useDynamicMaster = effectiveMaster != null;
            string connName = useDynamicMaster ? "Dynamic connector" : "Connector";
            writer.WriteAttributeString("Name", connName);
            writer.WriteAttributeString("NameU", connName);
            writer.WriteAttributeString("Type", "Shape");
            if (useDynamicMaster) {
                writer.WriteAttributeString("Master", GetPackageMasterId(packageMasters, effectiveMaster!));
            }
            string? defaultStyle = useDynamicMaster ? null : "0";
            VisioNativeStyleReferences.Write(writer, connector.NativeStyleReferences, defaultStyle, defaultStyle, defaultStyle);

            WriteConnectorShapeBody(writer, ns, connector, persistedIds, layerIndexes);
            writer.WriteEndElement();
        }

        private void WriteConnectorShapeBody(XmlWriter writer, string ns, VisioConnector connector, IReadOnlyDictionary<string, string> persistedIds, IReadOnlyDictionary<string, int> layerIndexes) {
            ComputeConnectorEndpoints(connector, out double startX, out double startY, out double endX, out double endY);
            var glue = (
                Start: GetConnectionPointGlueFormula(connector.From, connector.FromConnectionPoint, persistedIds),
                End: GetConnectionPointGlueFormula(connector.To, connector.ToConnectionPoint, persistedIds));
            KeyValuePair<string, string>? connectorOriginalId = GetOriginalIdEntry(persistedIds, connector.Id);

            if (connector.PreservedShapeChildren.Count > 0) {
                HashSet<string> emittedTokens = new(StringComparer.OrdinalIgnoreCase);
                bool wroteMissingCells = false;
                foreach (VisioConnector.PreservedShapeChildEntry entry in connector.PreservedShapeChildren) {
                    // A shape's cells must come before its sections and text, so cells
                    // the source did not have are written before the first of those.
                    if (!wroteMissingCells && IsNonCellShapeChild(entry.RawElement, entry.Token)) {
                        WriteMissingConnectorCells(writer, ns, connector, emittedTokens, startX, startY, endX, endY, layerIndexes, glue);
                        wroteMissingCells = true;
                    }

                    if (entry.RawElement != null) {
                        string? name = (string?)entry.RawElement.Attribute("N");
                        if (entry.RawElement.Name.LocalName == "Cell" && VisioConnectorGeometry.IsTransformCell(name)) {
                            WriteConnectorTransform(writer, ns, connector, name, entry.RawElement);
                            emittedTokens.Add("Cell:" + name);
                        } else entry.RawElement.WriteTo(writer);
                        continue;
                    }

                    if (entry.Token is string token &&
                        !string.IsNullOrWhiteSpace(token) &&
                        emittedTokens.Add(token) &&
                        TryWriteConnectorShapeChildToken(writer, ns, connector, connectorOriginalId, token, startX, startY, endX, endY, layerIndexes, glue)) {
                        continue;
                    }
                }

                WriteRemainingConnectorShapeChildren(writer, ns, connector, connectorOriginalId, emittedTokens, startX, startY, endX, endY, layerIndexes, glue);
                return;
            }

            WriteConnectorTransform(writer, ns, connector);
            WriteConnectorEndpoints(writer, ns, connector, startX, startY, endX, endY, glue);
            WriteRemainingModeledConnectorCells(writer, ns, connector, new HashSet<string>(StringComparer.OrdinalIgnoreCase), startX, startY, endX, endY, layerIndexes);
            WritePreservedConnectorCells(writer, connector.PreservedCellElements.Where(cell =>
                !VisioConnectorGeometry.IsTransformCell((string?)cell.Attribute("N")) &&
                !string.Equals((string?)cell.Attribute("N"), "LineColorTrans", StringComparison.OrdinalIgnoreCase)));
            WritePreservedConnectorSections(writer, connector.PreservedNonGeometrySections);
            WriteTextStyleSections(writer, ns, connector.TextStyle, connector.CharacterSectionSource, connector.ParagraphSectionSource, connector.PreservedNonGeometrySections);
            WriteHyperlinkSection(writer, ns, connector.HyperlinkList, VisioHyperlinkRowNames.Inherited(connector, this));
            WriteConnectorGeometry(writer, connector, glue);
            WriteDataSection(writer, ns, GetConnectorLabelData(connector), connector.PreservedDataRows, connectorOriginalId, connector.ShapeDataList, connector.ShapeDataSectionName);
            WriteTextElement(writer, ns, connector.Label, connector.PreservedTextElement, connector.PreservedTextValue);
        }

        private static void ComputeConnectorEndpoints(VisioConnector connector, out double startX, out double startY, out double endX, out double endY) {
            VisioConnectorEndpoints.Resolve(connector, out startX, out startY, out endX, out endY);
        }

        private static void WriteConnectorLineTransparency(XmlWriter writer, string ns, VisioConnector connector) {
            XElement? original = connector.PreservedCellElements.FirstOrDefault(cell =>
                string.Equals((string?)cell.Attribute("N"), "LineColorTrans", StringComparison.OrdinalIgnoreCase));
            // Retain the exact native cache/formula when the modeled alpha has not changed.
            if (original != null && VisioShapeGeometry.TryParseLiteralWithoutShape((string?)original.Attribute("V"), out double transparency) &&
                transparency >= 0 && transparency <= 1 && (byte)Math.Round(255 * (1 - transparency)) == connector.LineColor.A) {
                original.WriteTo(writer);
            } else WriteCell(writer, ns, "LineColorTrans", 1 - connector.LineColor.A / 255D);
        }

        private bool TryWriteConnectorShapeChildToken(
            XmlWriter writer,
            string ns,
            VisioConnector connector,
            KeyValuePair<string, string>? connectorOriginalId,
            string token,
            double startX,
            double startY,
            double endX,
            double endY,
            IReadOnlyDictionary<string, int> layerIndexes,
            (string? Start, string? End) glue) {
            if (string.Equals(token, "XForm1D", StringComparison.OrdinalIgnoreCase)) {
                WriteConnectorEndpoints(writer, ns, connector, startX, startY, endX, endY, glue);
                return true;
            }

            if (string.Equals(token, "Section:Geometry", StringComparison.OrdinalIgnoreCase)) {
                WriteConnectorGeometry(writer, connector, glue);
                return true;
            }

            if (string.Equals(token, "Section:Hyperlink", StringComparison.OrdinalIgnoreCase)) {
                WriteHyperlinkSection(writer, ns, connector.HyperlinkList, VisioHyperlinkRowNames.Inherited(connector, this));
                return true;
            }

            if (string.Equals(token, "Section:Char", StringComparison.OrdinalIgnoreCase)) {
                WriteCharSection(writer, ns, connector.TextStyle, connector.CharacterSectionSource, connector.PreservedNonGeometrySections);
                return true;
            }

            if (string.Equals(token, "Section:Para", StringComparison.OrdinalIgnoreCase)) {
                WriteParaSection(writer, ns, connector.TextStyle, connector.ParagraphSectionSource, connector.PreservedNonGeometrySections);
                return true;
            }

            if (string.Equals(token, "Section:Prop", StringComparison.OrdinalIgnoreCase)) {
                WriteDataSection(writer, ns, GetConnectorLabelData(connector), connector.PreservedDataRows, connectorOriginalId, connector.ShapeDataList, connector.ShapeDataSectionName);
                return true;
            }

            if (string.Equals(token, "Text", StringComparison.OrdinalIgnoreCase)) {
                WriteTextElement(writer, ns, connector.Label, connector.PreservedTextElement, connector.PreservedTextValue);
                return true;
            }

            if (token.StartsWith("Cell:", StringComparison.OrdinalIgnoreCase)) {
                return TryWriteModeledConnectorCell(writer, ns, connector, token.Substring("Cell:".Length), startX, startY, endX, endY, layerIndexes, glue);
            }

            return false;
        }

        private void WriteRemainingConnectorCells(
            XmlWriter writer,
            string ns,
            VisioConnector connector,
            ISet<string> emittedTokens,
            double startX,
            double startY,
            double endX,
            double endY,
            IReadOnlyDictionary<string, int> layerIndexes,
            (string? Start, string? End) glue) {
            foreach (string name in ConnectorTransformCells)
                if (emittedTokens.Add("Cell:" + name)) WriteConnectorTransform(writer, ns, connector, name);

            // An XForm1D element holds all four endpoint cells.
            if (!emittedTokens.Contains("XForm1D")) {
                if (emittedTokens.Add("Cell:BeginX")) WriteConnectorEndpointCell(writer, ns, connector, "BeginX", startX, glue.Start);
                if (emittedTokens.Add("Cell:BeginY")) WriteConnectorEndpointCell(writer, ns, connector, "BeginY", startY, glue.Start);
                if (emittedTokens.Add("Cell:EndX")) WriteConnectorEndpointCell(writer, ns, connector, "EndX", endX, glue.End);
                if (emittedTokens.Add("Cell:EndY")) WriteConnectorEndpointCell(writer, ns, connector, "EndY", endY, glue.End);
            }

            WriteRemainingModeledConnectorCells(writer, ns, connector, emittedTokens, startX, startY, endX, endY, layerIndexes);
        }

        // Writes only the cells the source does not have: the ones it has stay where they are in its order.
        private void WriteMissingConnectorCells(
            XmlWriter writer,
            string ns,
            VisioConnector connector,
            ISet<string> emittedTokens,
            double startX,
            double startY,
            double endX,
            double endY,
            IReadOnlyDictionary<string, int> layerIndexes,
            (string? Start, string? End) glue) {
            HashSet<string> sourceTokens = new(StringComparer.OrdinalIgnoreCase);
            foreach (VisioConnector.PreservedShapeChildEntry entry in connector.PreservedShapeChildren) {
                if (entry.Token is string token) {
                    sourceTokens.Add(token);
                } else if (entry.RawElement != null && entry.RawElement.Name.LocalName == "Cell") {
                    string? name = (string?)entry.RawElement.Attribute("N");
                    if (VisioConnectorGeometry.IsTransformCell(name)) {
                        sourceTokens.Add("Cell:" + name);
                    }
                }
            }

            HashSet<string> handledTokens = new(emittedTokens, StringComparer.OrdinalIgnoreCase);
            handledTokens.UnionWith(sourceTokens);
            WriteRemainingConnectorCells(writer, ns, connector, handledTokens, startX, startY, endX, endY, layerIndexes, glue);
            handledTokens.ExceptWith(sourceTokens);
            emittedTokens.UnionWith(handledTokens);
        }

        private void WriteRemainingConnectorShapeChildren(
            XmlWriter writer,
            string ns,
            VisioConnector connector,
            KeyValuePair<string, string>? connectorOriginalId,
            ISet<string> emittedTokens,
            double startX,
            double startY,
            double endX,
            double endY,
            IReadOnlyDictionary<string, int> layerIndexes,
            (string? Start, string? End) glue) {
            WriteRemainingConnectorCells(writer, ns, connector, emittedTokens, startX, startY, endX, endY, layerIndexes, glue);

            if (emittedTokens.Add("Section:Hyperlink")) {
                WriteHyperlinkSection(writer, ns, connector.HyperlinkList, VisioHyperlinkRowNames.Inherited(connector, this));
            }

            if (emittedTokens.Add("Section:Char")) {
                WriteCharSection(writer, ns, connector.TextStyle, connector.CharacterSectionSource, connector.PreservedNonGeometrySections);
            }

            if (emittedTokens.Add("Section:Para")) {
                WriteParaSection(writer, ns, connector.TextStyle, connector.ParagraphSectionSource, connector.PreservedNonGeometrySections);
            }

            if (emittedTokens.Add("Section:Geometry")) {
                WriteConnectorGeometry(writer, connector, glue);
            }

            if (emittedTokens.Add("Section:Prop")) {
                WriteDataSection(writer, ns, GetConnectorLabelData(connector), connector.PreservedDataRows, connectorOriginalId, connector.ShapeDataList, connector.ShapeDataSectionName);
            }

            if (emittedTokens.Add("Text")) {
                WriteTextElement(writer, ns, connector.Label, connector.PreservedTextElement, connector.PreservedTextValue);
            }
        }

        private void WriteRemainingModeledConnectorCells(XmlWriter writer, string ns, VisioConnector connector, ISet<string> emittedTokens, double startX, double startY, double endX, double endY, IReadOnlyDictionary<string, int> layerIndexes) {
            // While the connector keeps the master its missing line and fill cells come from,
            // a local copy would override that master and its styles with the resolved values.
            bool keepsInheritance = connector.InheritsLoadedPaint &&
                                    ReferenceEquals(ResolveEffectiveMaster(connector), connector.LoadedPaintMaster);
            foreach (string cellName in ConnectorModeledCellOrder) {
                string token = GetModeledCellToken(cellName);
                if (emittedTokens.Add(token) && !(keepsInheritance && InheritsConnectorPaintCell(connector, cellName))) {
                    TryWriteModeledConnectorCell(writer, ns, connector, cellName, startX, startY, endX, endY, layerIndexes);
                }
            }
        }

        // Write an inherited line cell only when it was set through the API; the fill cells have no API.
        private static bool InheritsConnectorPaintCell(VisioConnector connector, string cellName) {
            switch (cellName) {
                case "LineWeight":
                    return !connector.HasExplicitLineWeight;
                case "LinePattern":
                    return !connector.HasExplicitLinePattern && connector.SavedLinePattern == connector.LinePattern;
                case "LineColor":
                    return !connector.HasExplicitLineColor;
                case "LineColorTrans":
                    return !connector.HasExplicitLineColorTrans;
                case "FillPattern":
                case "FillForegnd":
                    return connector.NativeFillCell(cellName) == null;
                default:
                    return false;
            }
        }

        private bool TryWriteModeledConnectorCell(XmlWriter writer, string ns, VisioConnector connector, string cellName,
            double startX, double startY, double endX, double endY, IReadOnlyDictionary<string, int> layerIndexes,
            (string? Start, string? End) glue = default) {
            switch (cellName) {
                case "BeginX":
                    WriteConnectorEndpointCell(writer, ns, connector, "BeginX", startX, glue.Start);
                    return true;
                case "BeginY":
                    WriteConnectorEndpointCell(writer, ns, connector, "BeginY", startY, glue.Start);
                    return true;
                case "EndX":
                    WriteConnectorEndpointCell(writer, ns, connector, "EndX", endX, glue.End);
                    return true;
                case "EndY":
                    WriteConnectorEndpointCell(writer, ns, connector, "EndY", endY, glue.End);
                    return true;
                case "LineWeight":
                    WriteCell(writer, ns, "LineWeight", connector.LineWeight);
                    return true;
                case "LinePattern":
                    WriteCell(writer, ns, "LinePattern", connector.SavedLinePattern);
                    return true;
                case "LineColor":
                    WriteCellValue(writer, ns, "LineColor", connector.LineColor.ToVisioHex());
                    return true;
                case "LineColorTrans":
                    WriteConnectorLineTransparency(writer, ns, connector);
                    return true;
                case "FillPattern" or "FillForegnd" when connector.NativeFillCell(cellName) is XElement fill:
                    fill.WriteTo(writer);
                    return true;
                case "FillPattern":
                    WriteCell(writer, ns, "FillPattern", 0);
                    return true;
                case "FillForegnd":
                    WriteCellValue(writer, ns, "FillForegnd", Color.Transparent.ToVisioHex());
                    return true;
                case "OneD":
                    WriteCell(writer, ns, "OneD", 1);
                    return true;
                case "LayerMember":
                    WriteLayerMemberCell(writer, ns, connector.LayerNames, layerIndexes, connector.NativeLayerMembership);
                    return true;
                case "ShapeRouteStyle":
                    if (connector.RouteStyle.HasValue) {
                        WriteCell(writer, ns, "ShapeRouteStyle", (int)connector.RouteStyle.Value);
                    }
                    return true;
                case "ConLineRouteExt":
                    if (connector.RouteAppearance.HasValue) {
                        WriteCell(writer, ns, "ConLineRouteExt", (int)connector.RouteAppearance.Value);
                    }
                    return true;
                case "ConLineJumpStyle":
                    if (connector.LineJumpStyle.HasValue) {
                        WriteCell(writer, ns, "ConLineJumpStyle", (int)connector.LineJumpStyle.Value);
                    }
                    return true;
                case "ConLineJumpCode":
                    if (connector.LineJumpCode.HasValue) {
                        WriteCell(writer, ns, "ConLineJumpCode", (int)connector.LineJumpCode.Value);
                    }
                    return true;
                case "ConLineJumpDirX":
                    if (connector.HorizontalJumpDirection.HasValue) {
                        WriteCell(writer, ns, "ConLineJumpDirX", (int)connector.HorizontalJumpDirection.Value);
                    }
                    return true;
                case "ConLineJumpDirY":
                    if (connector.VerticalJumpDirection.HasValue) {
                        WriteCell(writer, ns, "ConLineJumpDirY", (int)connector.VerticalJumpDirection.Value);
                    }
                    return true;
                case "ConFixedCode":
                    if (connector.RerouteBehavior.HasValue) {
                        WriteCell(writer, ns, "ConFixedCode", (int)connector.RerouteBehavior.Value);
                    }
                    return true;
                case "BeginArrow":
                    if (connector.BeginArrowCode.HasValue) {
                        WriteCell(writer, ns, "BeginArrow", connector.BeginArrowCode.Value);
                    }
                    return true;
                case "EndArrow":
                    if (connector.EndArrowCode.HasValue) {
                        WriteCell(writer, ns, "EndArrow", connector.EndArrowCode.Value);
                    }
                    return true;
                case "LeftMargin":
                    if (connector.TextStyle?.LeftMarginInches.HasValue == true) {
                        WriteCell(writer, ns, "LeftMargin", connector.TextStyle.LeftMarginInches.Value);
                    }
                    return true;
                case "RightMargin":
                    if (connector.TextStyle?.RightMarginInches.HasValue == true) {
                        WriteCell(writer, ns, "RightMargin", connector.TextStyle.RightMarginInches.Value);
                    }
                    return true;
                case "TopMargin":
                    if (connector.TextStyle?.TopMarginInches.HasValue == true) {
                        WriteCell(writer, ns, "TopMargin", connector.TextStyle.TopMarginInches.Value);
                    }
                    return true;
                case "BottomMargin":
                    if (connector.TextStyle?.BottomMarginInches.HasValue == true) {
                        WriteCell(writer, ns, "BottomMargin", connector.TextStyle.BottomMarginInches.Value);
                    }
                    return true;
                case "VerticalAlign":
                    if (connector.TextStyle?.VerticalAlignment.HasValue == true) {
                        WriteCell(writer, ns, "VerticalAlign", (int)connector.TextStyle.VerticalAlignment.Value);
                    }
                    return true;
                case "TextBkgnd":
                    if (connector.DefaultLabelBackground is Color labelBackground) WriteCanonicalTextBackgroundColor(writer, ns, labelBackground);
                    else WriteTextBackgroundColorCell(writer, ns, connector.TextStyle);
                    return true;
                case "TextBkgndTrans":
                    WriteTextBackgroundTransparencyCell(writer, ns, connector.TextStyle);
                    return true;
                case "TxtAngle":
                    if (!string.IsNullOrEmpty(connector.Label) || connector.TextStyle?.TextAngle.HasValue == true || connector.LabelPlacement != null)
                        WriteFrameCell(writer, ns, connector.NativeFrameCells, "TxtAngle",
                            (VisioConnectorLabelFrame.ResolveAngle(connector) - VisioConnectorGeometry.CreateShape(connector).Angle) *
                            (connector.NativeGeometry?.AppliesTo(connector) == true ? connector.NativeGeometry.TextSign : 1));
                    return true;
                case "TxtPinX":
                    if (TryResolveConnectorLabelPlacement(connector, startX, startY, endX, endY, out double txtPinX, out _, out _, out _, out _, out _)) {
                        WriteFrameCell(writer, ns, connector.NativeFrameCells, "TxtPinX", txtPinX);
                    }
                    return true;
                case "TxtPinY":
                    if (TryResolveConnectorLabelPlacement(connector, startX, startY, endX, endY, out _, out double txtPinY, out _, out _, out _, out _)) {
                        WriteFrameCell(writer, ns, connector.NativeFrameCells, "TxtPinY", txtPinY);
                    }
                    return true;
                case "TxtWidth":
                    if (TryResolveConnectorLabelPlacement(connector, startX, startY, endX, endY, out _, out _, out double txtWidth, out _, out _, out _)) {
                        WriteFrameCell(writer, ns, connector.NativeFrameCells, "TxtWidth", txtWidth);
                    }
                    return true;
                case "TxtHeight":
                    if (TryResolveConnectorLabelPlacement(connector, startX, startY, endX, endY, out _, out _, out _, out double txtHeight, out _, out _)) {
                        WriteFrameCell(writer, ns, connector.NativeFrameCells, "TxtHeight", txtHeight);
                    }
                    return true;
                case "TxtLocPinX":
                    if (TryResolveConnectorLabelPlacement(connector, startX, startY, endX, endY, out _, out _, out _, out _, out double txtLocPinX, out _)) {
                        WriteFrameCell(writer, ns, connector.NativeFrameCells, "TxtLocPinX", txtLocPinX);
                    }
                    return true;
                case "TxtLocPinY":
                    if (TryResolveConnectorLabelPlacement(connector, startX, startY, endX, endY, out _, out _, out _, out _, out _, out double txtLocPinY)) {
                        WriteFrameCell(writer, ns, connector.NativeFrameCells, "TxtLocPinY", txtLocPinY);
                    }
                    return true;
                default:
                    if (TryWriteProtectionCell(writer, ns, connector.Protection, cellName)) {
                        return true;
                    }

                    return false;
            }
        }

        private static string? GetConnectionPointGlueFormula(VisioShape? shape, VisioConnectionPoint? point,
            IReadOnlyDictionary<string, string> persistedIds) {
            if (shape == null || point == null) return null;
            var (xCell, pointIndex) = ResolveConnectionCell(shape, point);
            if (!pointIndex.HasValue) return null;

            // Both Begin/End coordinate cells use the same point-valued ShapeSheet formula.
            // The Connect row records the attachment, while this formula keeps it live in Visio.
            string sheet = "Sheet." + GetPersistedId(persistedIds, shape.Id) + "!";
            string yCell = "Connections.Y" + XmlConvert.ToString((long)pointIndex.Value + 1);
            return $"PAR(PNT({sheet}{xCell},{sheet}{yCell}))";
        }

        private static void WriteConnectorEndpoints(XmlWriter writer, string ns, VisioConnector connector,
            double startX, double startY, double endX, double endY, (string? Start, string? End) glue) {
            WriteConnectorEndpointCell(writer, ns, connector, "BeginX", startX, glue.Start);
            WriteConnectorEndpointCell(writer, ns, connector, "BeginY", startY, glue.Start);
            WriteConnectorEndpointCell(writer, ns, connector, "EndX", endX, glue.End);
            WriteConnectorEndpointCell(writer, ns, connector, "EndY", endY, glue.End);
        }

        private static void WriteConnectorEndpointCell(
            XmlWriter writer,
            string ns,
            VisioConnector connector,
            string cellName,
            double value,
            string? glueFormula) {
            if (connector.PreservedEndpointCellElements.TryGetValue(cellName,
                    out XElement? preserved)) {
                XElement current = new(preserved);
                current.Name = XName.Get("Cell", ns);
                current.SetAttributeValue("N", cellName);
                current.SetAttributeValue("V", ToVisioString(value));
                current.WriteTo(writer);
                return;
            }

            WriteCell(writer, ns, cellName, value, unit: null, formula: glueFormula);
        }

        private static bool TryResolveConnectorLabelPlacement(
            VisioConnector connector,
            double startX,
            double startY,
            double endX,
            double endY,
            out double pinX,
            out double pinY,
            out double width,
            out double height,
            out double locPinX,
            out double locPinY) {
            pinX = 0D;
            pinY = 0D;
            width = 0D;
            height = 0D;
            locPinX = 0D;
            locPinY = 0D;

            VisioConnectorLabelPlacement? placement = VisioConnectorLabelFrame.ResolvePlacement(connector);
            if (placement == null) {
                return false;
            }

            width = placement.WidthInches;
            height = placement.HeightInches;
            locPinX = placement.GetLocPinX();
            locPinY = placement.GetLocPinY();

            if (placement.AbsolutePinX.HasValue && placement.AbsolutePinY.HasValue) {
                pinX = placement.AbsolutePinX.Value;
                pinY = placement.AbsolutePinY.Value;
            } else {
                (pinX, pinY) = ResolveConnectorPathPoint(connector, startX, startY, endX, endY, placement.Position);
                pinX += placement.OffsetXInches;
                pinY += placement.OffsetYInches;
            }
            VisioShape frame = VisioConnectorGeometry.CreateShape(connector);
            OfficeIMO.Drawing.OfficePoint local = VisioConnectorEndpoints.ToLocalPoint(frame, new OfficeIMO.Drawing.OfficePoint(pinX, pinY));
            bool native = connector.NativeGeometry?.AppliesTo(connector) == true;
            pinX = native && connector.NativeGeometry!.FlipX ? frame.WidthInches - local.X : local.X;
            pinY = native && connector.NativeGeometry!.FlipY ? frame.HeightInches - local.Y : local.Y;
            return true;
        }

        private static (double X, double Y) ResolveConnectorPathPoint(VisioConnector connector, double startX, double startY, double endX, double endY, double position) {
            List<(double X, double Y)> points = VisioConnectorGeometry.GetPoints(connector);

            return OfficeIMO.Drawing.OfficeGeometry.InterpolatePolyline(points, position);
        }
    }
}
