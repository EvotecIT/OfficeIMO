using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {

        private static double ResolveLocalPin(double value, double extent, bool hasExplicitValue) =>
            hasExplicitValue || Math.Abs(value) > double.Epsilon ? value : extent / 2;

        private void WriteShapeElement(XmlWriter writer, string ns, VisioShape shape, IReadOnlyDictionary<string, string> persistedIds, IReadOnlyDictionary<string, VisioMaster> effectiveMasters, IReadOnlyList<PackageMasterEntry> packageMasters, IReadOnlyDictionary<string, int> layerIndexes) {
            writer.WriteStartElement("Shape", ns);
            writer.WriteAttributeString("ID", GetPersistedId(persistedIds, shape.Id));
            string shapeName = shape.Name ?? shape.NameU ?? $"Shape{shape.Id}";
            writer.WriteAttributeString("Name", shapeName);
            VisioMaster? effectiveMaster = TryGetEffectiveMaster(effectiveMasters, shape);
            writer.WriteAttributeString("NameU", shape.NameU ?? effectiveMaster?.NameU ?? shapeName);

            bool isRawMasterBackedShape = effectiveMaster != null && UsesRawMasterInstanceChildren(shape, effectiveMaster);
            bool useLocalGeometryForGeneratedStencil = effectiveMaster != null &&
                                                       effectiveMaster.RawMasterContentXml == null &&
                                                       VisioStencilMetadata.HasStencilMetadata(shape);
            bool isRawMasterGroup = isRawMasterBackedShape &&
                                    string.Equals(effectiveMaster!.Shape.Type, "Group", StringComparison.OrdinalIgnoreCase);
            bool isGroup = string.Equals(shape.Type, "Group", StringComparison.OrdinalIgnoreCase) ||
                           shape.Children.Count > 0 ||
                           isRawMasterGroup;
            writer.WriteAttributeString("Type", isGroup ? "Group" : VisioForeignImage.IsForeign(shape) ? "Foreign" : "Shape");
            string? defaultStyle = isRawMasterBackedShape ? null : "0";
            VisioNativeStyleReferences.Write(writer, shape.NativeStyleReferences, defaultStyle, defaultStyle, defaultStyle);

            if (effectiveMaster != null) {
                writer.WriteAttributeString("Master", GetPackageMasterId(packageMasters, effectiveMaster));
                if (!useLocalGeometryForGeneratedStencil && shape.MasterShapeId != null) {
                    writer.WriteAttributeString("MasterShape", shape.MasterShapeId);
                }
            }

            KeyValuePair<string, string>? originalIdEntry = GetOriginalIdEntry(persistedIds, shape.Id);
            bool wroteChildShapesInBody = false;
            if (effectiveMaster != null && !useLocalGeometryForGeneratedStencil && (isRawMasterBackedShape || !isGroup)) {
                WriteMasterBackedShapeBody(writer, ns, shape, effectiveMaster, originalIdEntry, persistedIds, layerIndexes);
                wroteChildShapesInBody = isRawMasterBackedShape;
            } else if (shape.PreservedShapeChildren.Count > 0) {
                wroteChildShapesInBody = WriteStandaloneShapeBodyWithPreservedChildOrder(writer, ns, shape, isGroup, originalIdEntry, persistedIds, effectiveMasters, packageMasters, layerIndexes);
            } else {
                WriteStandaloneShapeBody(writer, ns, shape, effectiveMaster, isGroup, originalIdEntry, persistedIds, layerIndexes);
            }

            if (!wroteChildShapesInBody && isGroup && shape.Children.Count > 0) {
                WriteChildShapesContainer(writer, ns, shape, persistedIds, effectiveMasters, packageMasters, layerIndexes);
            }

            writer.WriteEndElement();
        }

        private void WriteMasterBackedShapeBody(XmlWriter writer, string ns, VisioShape shape, VisioMaster master, KeyValuePair<string, string>? originalIdEntry, IReadOnlyDictionary<string, string> persistedIds, IReadOnlyDictionary<string, int> layerIndexes) {
            VisioShape masterShape = shape.MasterShape ?? master.Shape;
            if (WriteMasterDeltasOnly && UsesRawMasterInstanceChildren(shape, master)) {
                double masterWidth = masterShape.WidthInches > 0 ? masterShape.WidthInches : 1;
                double masterHeight = masterShape.HeightInches > 0 ? masterShape.HeightInches : 1;
                double width = shape.WidthInches > 0 ? shape.WidthInches : masterWidth;
                double height = shape.HeightInches > 0 ? shape.HeightInches : masterHeight;
                double locPinX = ResolveLocalPin(shape.LocPinXInches, width, shape.HasExplicitLocPinX);
                double locPinY = ResolveLocalPin(shape.LocPinYInches, height, shape.HasExplicitLocPinY);
                double masterLocPinX = ResolveLocalPin(masterShape.LocPinXInches, masterWidth, masterShape.HasExplicitLocPinX);
                double masterLocPinY = ResolveLocalPin(masterShape.LocPinYInches, masterHeight, masterShape.HasExplicitLocPinY);
                bool sizeDiffers = Math.Abs(width - masterWidth) > 1e-12 ||
                                   Math.Abs(height - masterHeight) > 1e-12;
                bool locPinDiffers = Math.Abs(locPinX - masterLocPinX) > 1e-12 ||
                                     Math.Abs(locPinY - masterLocPinY) > 1e-12;
                if (sizeDiffers || locPinDiffers || Math.Abs(shape.Angle) > 1e-12) {
                    WriteXForm(writer, ns, shape.PinXInches, shape.PinYInches, width, height, locPinX, locPinY, shape.Angle, shape.NativeFrameCells);
                } else {
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "PinX", shape.PinXInches);
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "PinY", shape.PinYInches);
                    WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "Width", width);
                    WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "Height", height);
                    WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "LocPinX", locPinX);
                    WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "LocPinY", locPinY);
                    WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "Angle", shape.Angle);
                }

                WriteCell(writer, ns, "ObjType", 1);
                WriteLayerMemberCell(writer, ns, shape.LayerNames, layerIndexes, shape.NativeLayerMembership);
                WriteRelationshipCell(writer, ns, shape, persistedIds);
                WriteShapeLayoutCells(writer, ns, shape);
                WriteProtectionCells(writer, ns, shape.Protection);
                WritePreservedElements(writer, shape.PreservedCellElements);
                WritePreservedElements(writer, shape.PreservedNonGeometrySections);
                WriteUserSection(writer, ns, shape.UserCellList);
                WriteHyperlinkSection(writer, ns, shape.HyperlinkList, masterShape.HyperlinkList);
                WriteConnectionSection(writer, ns, shape);
                WriteDataSection(writer, ns, shape.Data, shape.PreservedDataRows, originalIdEntry, shape.ShapeDataList, shape.ShapeDataSectionName);
                WriteTextElement(writer, ns, shape.Text, shape.PreservedTextElement, shape.PreservedTextValue, forceEmpty: shape.Master != null, inherited: shape.HasInheritedText);
                WriteRawMasterInstanceChildShapes(writer, ns, shape, master, persistedIds);
                return;
            }

            if (WriteMasterDeltasOnly) {
                double masterWidth = masterShape.WidthInches > 0 ? masterShape.WidthInches : 1;
                double masterHeight = masterShape.HeightInches > 0 ? masterShape.HeightInches : 1;
                bool hasWidth = shape.WidthInches > 0;
                bool hasHeight = shape.HeightInches > 0;
                bool sizeDiffers = (hasWidth && Math.Abs(shape.WidthInches - masterWidth) > 1e-12) ||
                                   (hasHeight && Math.Abs(shape.HeightInches - masterHeight) > 1e-12);

                if (sizeDiffers) {
                    double width = hasWidth ? shape.WidthInches : masterWidth;
                    double height = hasHeight ? shape.HeightInches : masterHeight;
                    double locPinX = ResolveLocalPin(shape.LocPinXInches, width, shape.HasExplicitLocPinX);
                    double locPinY = ResolveLocalPin(shape.LocPinYInches, height, shape.HasExplicitLocPinY);
                    WriteXForm(writer, ns, shape.PinXInches, shape.PinYInches, width, height, locPinX, locPinY, shape.Angle, shape.NativeFrameCells);
                } else {
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "PinX", shape.PinXInches);
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "PinY", shape.PinYInches);
                    WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "Width", hasWidth ? shape.WidthInches : masterWidth);
                    WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "Height", hasHeight ? shape.HeightInches : masterHeight);

                    double masterLocPinX = ResolveLocalPin(masterShape.LocPinXInches, masterWidth, masterShape.HasExplicitLocPinX);
                    double masterLocPinY = ResolveLocalPin(masterShape.LocPinYInches, masterHeight, masterShape.HasExplicitLocPinY);
                    if ((shape.HasExplicitLocPinX || Math.Abs(shape.LocPinXInches) > double.Epsilon) && Math.Abs(shape.LocPinXInches - masterLocPinX) > 1e-12) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "LocPinX", shape.LocPinXInches);
                    } else {
                        WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "LocPinX", masterLocPinX);
                    }
                    if ((shape.HasExplicitLocPinY || Math.Abs(shape.LocPinYInches) > double.Epsilon) && Math.Abs(shape.LocPinYInches - masterLocPinY) > 1e-12) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "LocPinY", shape.LocPinYInches);
                    } else {
                        WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "LocPinY", masterLocPinY);
                    }
                    if (Math.Abs(shape.Angle - masterShape.Angle) > 1e-12) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "Angle", shape.Angle);
                    } else {
                        WriteLoadedFrameCell(writer, ns, shape.NativeFrameCells, "Angle", shape.Angle);
                    }
                }

            WriteCell(writer, ns, "ObjType", 1);
            WriteLayerMemberCell(writer, ns, shape.LayerNames, layerIndexes, shape.NativeLayerMembership);
            WriteRelationshipCell(writer, ns, shape, persistedIds);
            WriteShapeLayoutCells(writer, ns, shape);
            WriteProtectionCells(writer, ns, shape.Protection);
            WriteTextBlockCells(writer, ns, shape.TextStyle, nativeCells: shape.NativeFrameCells);
            WriteCell(writer, ns, "LineWeight", shape.LineWeight);
                WriteCell(writer, ns, "LinePattern", shape.LinePattern);
                WriteCellValue(writer, ns, "LineColor", shape.LineColor.ToVisioHex());
                WriteCell(writer, ns, "FillPattern", shape.FillPattern);
                WriteCellValue(writer, ns, "FillForegnd", shape.FillColor.ToVisioHex());
                WritePreservedElements(writer, shape.PreservedCellElements);
                WritePreservedElements(writer, shape.PreservedNonGeometrySections);
                WriteUserSection(writer, ns, shape.UserCellList);
                WriteTextStyleSections(writer, ns, shape.TextStyle, shape.CharacterSectionSource, shape.ParagraphSectionSource, shape.PreservedNonGeometrySections);
                WriteHyperlinkSection(writer, ns, shape.HyperlinkList, masterShape.HyperlinkList);
                double geometryWidth = shape.WidthInches > 0 ? shape.WidthInches : masterWidth;
                double geometryHeight = shape.HeightInches > 0 ? shape.HeightInches : masterHeight;
                WriteShapeGeometry(writer, ns, shape, master.NameU, geometryWidth, geometryHeight, writeGeneratedGeometryWhenEmpty: false);
                WriteConnectionSection(writer, ns, shape);
                WriteDataSection(writer, ns, shape.Data, shape.PreservedDataRows, originalIdEntry, shape.ShapeDataList, shape.ShapeDataSectionName);
                WriteTextElement(writer, ns, shape.Text, shape.PreservedTextElement, shape.PreservedTextValue, forceEmpty: shape.Master != null, inherited: shape.HasInheritedText);
                return;
            }

            double widthValue = shape.WidthInches;
            if (widthValue <= 0 && masterShape.WidthInches > 0) {
                widthValue = masterShape.WidthInches;
            }
            if (widthValue <= 0) {
                widthValue = 1;
            }

            double heightValue = shape.HeightInches;
            if (heightValue <= 0 && masterShape.HeightInches > 0) {
                heightValue = masterShape.HeightInches;
            }
            if (heightValue <= 0) {
                heightValue = 1;
            }

            double locPinXValue = ResolveLocalPin(shape.LocPinXInches, widthValue, shape.HasExplicitLocPinX);
            double locPinYValue = ResolveLocalPin(shape.LocPinYInches, heightValue, shape.HasExplicitLocPinY);

            WriteXForm(writer, ns, shape.PinXInches, shape.PinYInches, widthValue, heightValue, locPinXValue, locPinYValue, shape.Angle, shape.NativeFrameCells);
            WriteCell(writer, ns, "LineWeight", shape.LineWeight);
            WriteCell(writer, ns, "LinePattern", shape.LinePattern);
            WriteCellValue(writer, ns, "LineColor", shape.LineColor.ToVisioHex());
            WriteCell(writer, ns, "FillPattern", shape.FillPattern);
            WriteCellValue(writer, ns, "FillForegnd", shape.FillColor.ToVisioHex());
            WriteLayerMemberCell(writer, ns, shape.LayerNames, layerIndexes, shape.NativeLayerMembership);
            WriteRelationshipCell(writer, ns, shape, persistedIds);
            WriteShapeLayoutCells(writer, ns, shape);
            WriteProtectionCells(writer, ns, shape.Protection);
            WriteTextBlockCells(writer, ns, shape.TextStyle, nativeCells: shape.NativeFrameCells);
            WritePreservedElements(writer, shape.PreservedCellElements);
            WritePreservedElements(writer, shape.PreservedNonGeometrySections);
            WriteUserSection(writer, ns, shape.UserCellList);
            WriteTextStyleSections(writer, ns, shape.TextStyle, shape.CharacterSectionSource, shape.ParagraphSectionSource, shape.PreservedNonGeometrySections);
            WriteHyperlinkSection(writer, ns, shape.HyperlinkList, masterShape.HyperlinkList);
            WriteShapeGeometry(writer, ns, shape, master.NameU, widthValue, heightValue);
            WriteConnectionSection(writer, ns, shape);
            WriteDataSection(writer, ns, shape.Data, shape.PreservedDataRows, originalIdEntry, shape.ShapeDataList, shape.ShapeDataSectionName);
            WriteTextElement(writer, ns, shape.Text, shape.PreservedTextElement, shape.PreservedTextValue, forceEmpty: shape.Master != null, inherited: shape.HasInheritedText);
        }

        private void WriteStandaloneShapeBody(XmlWriter writer, string ns, VisioShape shape, VisioMaster? effectiveMaster, bool isGroup, KeyValuePair<string, string>? originalIdEntry, IReadOnlyDictionary<string, string> persistedIds, IReadOnlyDictionary<string, int> layerIndexes) {
            double width = shape.WidthInches > 0 ? shape.WidthInches : 1;
            double height = shape.HeightInches > 0 ? shape.HeightInches : 1;
            double locPinX = ResolveLocalPin(shape.LocPinXInches, width, shape.HasExplicitLocPinX);
            double locPinY = ResolveLocalPin(shape.LocPinYInches, height, shape.HasExplicitLocPinY);

            WriteXForm(writer, ns, shape.PinXInches, shape.PinYInches, width, height, locPinX, locPinY, shape.Angle, shape.NativeFrameCells);
            WriteCell(writer, ns, "LineWeight", shape.LineWeight);
            WriteCell(writer, ns, "LinePattern", shape.LinePattern);
            WriteCellValue(writer, ns, "LineColor", shape.LineColor.ToVisioHex());
            WriteCell(writer, ns, "FillPattern", shape.FillPattern);
            WriteCellValue(writer, ns, "FillForegnd", shape.FillColor.ToVisioHex());
            if (!isGroup) {
                WriteCell(writer, ns, "ObjType", 1);
            }
            WriteLayerMemberCell(writer, ns, shape.LayerNames, layerIndexes, shape.NativeLayerMembership);
            WriteRelationshipCell(writer, ns, shape, persistedIds);
            WriteShapeLayoutCells(writer, ns, shape);
            WriteProtectionCells(writer, ns, shape.Protection);
            WriteTextBlockCells(writer, ns, shape.TextStyle, nativeCells: shape.NativeFrameCells);
            WritePreservedElements(writer, shape.PreservedCellElements);
            WritePreservedElements(writer, shape.PreservedNonGeometrySections);
            WriteUserSection(writer, ns, shape.UserCellList);
            WriteTextStyleSections(writer, ns, shape.TextStyle, shape.CharacterSectionSource, shape.ParagraphSectionSource, shape.PreservedNonGeometrySections);
            WriteHyperlinkSection(writer, ns, shape.HyperlinkList, VisioHyperlinkRowNames.FromMaster(shape, effectiveMaster));
            WriteShapeGeometry(writer, ns, shape, shape.NameU, width, height, writeGeneratedGeometryWhenEmpty: !isGroup);
            WriteConnectionSection(writer, ns, shape);
            WriteDataSection(writer, ns, shape.Data, shape.PreservedDataRows, originalIdEntry, shape.ShapeDataList, shape.ShapeDataSectionName);
            WriteTextElement(writer, ns, shape.Text, shape.PreservedTextElement, shape.PreservedTextValue, forceEmpty: shape.Master != null, inherited: shape.HasInheritedText);
        }

        private bool WriteStandaloneShapeBodyWithPreservedChildOrder(
            XmlWriter writer,
            string ns,
            VisioShape shape,
            bool isGroup,
            KeyValuePair<string, string>? originalIdEntry,
            IReadOnlyDictionary<string, string> persistedIds,
            IReadOnlyDictionary<string, VisioMaster> effectiveMasters,
            IReadOnlyList<PackageMasterEntry> packageMasters,
            IReadOnlyDictionary<string, int> layerIndexes) {
            double width = shape.WidthInches > 0 ? shape.WidthInches : 1;
            double height = shape.HeightInches > 0 ? shape.HeightInches : 1;
            double locPinX = ResolveLocalPin(shape.LocPinXInches, width, shape.HasExplicitLocPinX);
            double locPinY = ResolveLocalPin(shape.LocPinYInches, height, shape.HasExplicitLocPinY);

            HashSet<string> emittedTokens = new(StringComparer.OrdinalIgnoreCase);
            bool wroteChildShapes = false;
            bool wroteMissingCells = false;
            foreach (VisioShape.PreservedShapeChildEntry entry in shape.PreservedShapeChildren) {
                // A shape's cells must come before its sections, text and child shapes,
                // so cells the source did not have are written before the first of those.
                if (!wroteMissingCells && IsNonCellShapeChild(entry.RawElement, entry.Token)) {
                    WriteMissingStandaloneShapeCells(writer, ns, shape, isGroup, emittedTokens, width, height, locPinX, locPinY, persistedIds, layerIndexes);
                    wroteMissingCells = true;
                }

                if (entry.RawElement != null) {
                    entry.RawElement.WriteTo(writer);
                    continue;
                }

                if (entry.Token is string token &&
                    !string.IsNullOrWhiteSpace(token) &&
                    emittedTokens.Add(token) &&
                    TryWriteStandaloneShapeChildToken(writer, ns, shape, isGroup, originalIdEntry, token, width, height, locPinX, locPinY, persistedIds, effectiveMasters, packageMasters, layerIndexes, ref wroteChildShapes)) {
                    if (string.Equals(token, "XForm", StringComparison.OrdinalIgnoreCase)) {
                        MarkShapeTransformCellTokens(emittedTokens);
                    }
                    continue;
                }
            }

            WriteRemainingStandaloneShapeChildren(writer, ns, shape, isGroup, originalIdEntry, emittedTokens, width, height, locPinX, locPinY, persistedIds, effectiveMasters, packageMasters, layerIndexes, ref wroteChildShapes);
            return wroteChildShapes;
        }

        private bool TryWriteStandaloneShapeChildToken(
            XmlWriter writer,
            string ns,
            VisioShape shape,
            bool isGroup,
            KeyValuePair<string, string>? originalIdEntry,
            string token,
            double width,
            double height,
            double locPinX,
            double locPinY,
            IReadOnlyDictionary<string, string> persistedIds,
            IReadOnlyDictionary<string, VisioMaster> effectiveMasters,
            IReadOnlyList<PackageMasterEntry> packageMasters,
            IReadOnlyDictionary<string, int> layerIndexes,
            ref bool wroteChildShapes) {
            if (string.Equals(token, "XForm", StringComparison.OrdinalIgnoreCase)) {
                WriteXForm(writer, ns, shape.PinXInches, shape.PinYInches, width, height, locPinX, locPinY, shape.Angle, shape.NativeFrameCells);
                return true;
            }

            if (token.StartsWith("Cell:", StringComparison.OrdinalIgnoreCase)) {
                return TryWriteModeledShapeCell(writer, ns, shape, token.Substring("Cell:".Length), isGroup, width, height, locPinX, locPinY, persistedIds, layerIndexes);
            }

            if (string.Equals(token, "Section:User", StringComparison.OrdinalIgnoreCase)) {
                WriteUserSection(writer, ns, shape.UserCellList);
                return true;
            }

            if (string.Equals(token, "Section:Char", StringComparison.OrdinalIgnoreCase)) {
                WriteCharSection(writer, ns, shape.TextStyle, shape.CharacterSectionSource, shape.PreservedNonGeometrySections);
                return true;
            }

            if (string.Equals(token, "Section:Para", StringComparison.OrdinalIgnoreCase)) {
                WriteParaSection(writer, ns, shape.TextStyle, shape.ParagraphSectionSource, shape.PreservedNonGeometrySections);
                return true;
            }

            if (string.Equals(token, "Section:Geometry", StringComparison.OrdinalIgnoreCase)) {
                WriteShapeGeometry(writer, ns, shape, shape.NameU, width, height, writeGeneratedGeometryWhenEmpty: !isGroup);
                return true;
            }

            if (string.Equals(token, "Section:Hyperlink", StringComparison.OrdinalIgnoreCase)) {
                WriteHyperlinkSection(writer, ns, shape.HyperlinkList, VisioHyperlinkRowNames.FromMaster(shape, TryGetEffectiveMaster(effectiveMasters, shape)));
                return true;
            }

            if (string.Equals(token, "Section:Connection", StringComparison.OrdinalIgnoreCase)) {
                WriteConnectionSection(writer, ns, shape);
                return true;
            }

            if (string.Equals(token, "Section:Prop", StringComparison.OrdinalIgnoreCase)) {
                WriteDataSection(writer, ns, shape.Data, shape.PreservedDataRows, originalIdEntry, shape.ShapeDataList, shape.ShapeDataSectionName);
                return true;
            }

            if (string.Equals(token, "Text", StringComparison.OrdinalIgnoreCase)) {
                WriteTextElement(writer, ns, shape.Text, shape.PreservedTextElement, shape.PreservedTextValue, forceEmpty: shape.Master != null, inherited: shape.HasInheritedText);
                return true;
            }

            if (string.Equals(token, "Shapes", StringComparison.OrdinalIgnoreCase)) {
                if (isGroup && shape.Children.Count > 0) {
                    WriteChildShapesContainer(writer, ns, shape, persistedIds, effectiveMasters, packageMasters, layerIndexes);
                }
                wroteChildShapes = true;
                return true;
            }

            return false;
        }

        private void WriteRemainingStandaloneShapeChildren(
            XmlWriter writer,
            string ns,
            VisioShape shape,
            bool isGroup,
            KeyValuePair<string, string>? originalIdEntry,
            ISet<string> emittedTokens,
            double width,
            double height,
            double locPinX,
            double locPinY,
            IReadOnlyDictionary<string, string> persistedIds,
            IReadOnlyDictionary<string, VisioMaster> effectiveMasters,
            IReadOnlyList<PackageMasterEntry> packageMasters,
            IReadOnlyDictionary<string, int> layerIndexes,
            ref bool wroteChildShapes) {
            WriteRemainingStandaloneShapeCells(writer, ns, shape, isGroup, emittedTokens, width, height, locPinX, locPinY, persistedIds, layerIndexes);

            if (emittedTokens.Add("Section:User")) {
                WriteUserSection(writer, ns, shape.UserCellList);
            }

            if (emittedTokens.Add("Section:Char")) {
                WriteCharSection(writer, ns, shape.TextStyle, shape.CharacterSectionSource, shape.PreservedNonGeometrySections);
            }

            if (emittedTokens.Add("Section:Para")) {
                WriteParaSection(writer, ns, shape.TextStyle, shape.ParagraphSectionSource, shape.PreservedNonGeometrySections);
            }

            if (emittedTokens.Add("Section:Hyperlink")) {
                WriteHyperlinkSection(writer, ns, shape.HyperlinkList, VisioHyperlinkRowNames.FromMaster(shape, TryGetEffectiveMaster(effectiveMasters, shape)));
            }

            if (emittedTokens.Add("Section:Geometry")) {
                WriteShapeGeometry(writer, ns, shape, shape.NameU, width, height, writeGeneratedGeometryWhenEmpty: !isGroup);
            }

            if (emittedTokens.Add("Section:Connection")) {
                WriteConnectionSection(writer, ns, shape);
            }

            if (emittedTokens.Add("Section:Prop")) {
                WriteDataSection(writer, ns, shape.Data, shape.PreservedDataRows, originalIdEntry, shape.ShapeDataList, shape.ShapeDataSectionName);
            }

            if (emittedTokens.Add("Text")) {
                WriteTextElement(writer, ns, shape.Text, shape.PreservedTextElement, shape.PreservedTextValue, forceEmpty: shape.Master != null, inherited: shape.HasInheritedText);
            }

            if (!wroteChildShapes && emittedTokens.Add("Shapes") && isGroup && shape.Children.Count > 0) {
                WriteChildShapesContainer(writer, ns, shape, persistedIds, effectiveMasters, packageMasters, layerIndexes);
                wroteChildShapes = true;
            }
        }

        private void WriteRemainingStandaloneShapeCells(
            XmlWriter writer,
            string ns,
            VisioShape shape,
            bool isGroup,
            ISet<string> emittedTokens,
            double width,
            double height,
            double locPinX,
            double locPinY,
            IReadOnlyDictionary<string, string> persistedIds,
            IReadOnlyDictionary<string, int> layerIndexes) {
            if (!HasAnyShapeTransformCellTokens(emittedTokens) && emittedTokens.Add("XForm")) {
                WriteXForm(writer, ns, shape.PinXInches, shape.PinYInches, width, height, locPinX, locPinY, shape.Angle, shape.NativeFrameCells);
                MarkShapeTransformCellTokens(emittedTokens);
            }

            WriteRemainingModeledShapeCells(writer, ns, shape, isGroup, width, height, locPinX, locPinY, emittedTokens, persistedIds, layerIndexes);
        }

        // Writes only the cells the source does not have: the ones it has stay where they are in its order.
        private void WriteMissingStandaloneShapeCells(
            XmlWriter writer,
            string ns,
            VisioShape shape,
            bool isGroup,
            ISet<string> emittedTokens,
            double width,
            double height,
            double locPinX,
            double locPinY,
            IReadOnlyDictionary<string, string> persistedIds,
            IReadOnlyDictionary<string, int> layerIndexes) {
            HashSet<string> sourceTokens = new(StringComparer.OrdinalIgnoreCase);
            foreach (VisioShape.PreservedShapeChildEntry entry in shape.PreservedShapeChildren) {
                if (entry.Token is string token) {
                    sourceTokens.Add(token);
                }
            }

            if (sourceTokens.Contains("XForm")) {
                MarkShapeTransformCellTokens(sourceTokens);
            }

            HashSet<string> handledTokens = new(emittedTokens, StringComparer.OrdinalIgnoreCase);
            handledTokens.UnionWith(sourceTokens);
            WriteRemainingStandaloneShapeCells(writer, ns, shape, isGroup, handledTokens, width, height, locPinX, locPinY, persistedIds, layerIndexes);
            handledTokens.ExceptWith(sourceTokens);
            emittedTokens.UnionWith(handledTokens);
        }

        // Whether a preserved child of a shape or connector is written as something other than cells.
        private static bool IsNonCellShapeChild(XElement? rawElement, string? token) {
            if (rawElement != null) {
                return !string.Equals(rawElement.Name.LocalName, "Cell", StringComparison.OrdinalIgnoreCase);
            }

            if (string.IsNullOrWhiteSpace(token)) {
                return false;
            }

            return !string.Equals(token, "XForm", StringComparison.OrdinalIgnoreCase) &&
                   !string.Equals(token, "XForm1D", StringComparison.OrdinalIgnoreCase) &&
                   !token!.StartsWith("Cell:", StringComparison.OrdinalIgnoreCase);
        }

        private void WriteChildShapesContainer(
            XmlWriter writer,
            string ns,
            VisioShape shape,
            IReadOnlyDictionary<string, string> persistedIds,
            IReadOnlyDictionary<string, VisioMaster> effectiveMasters,
            IReadOnlyList<PackageMasterEntry> packageMasters,
            IReadOnlyDictionary<string, int> layerIndexes) {
            writer.WriteStartElement("Shapes", ns);
            foreach (VisioShape child in shape.Children) {
                WriteShapeElement(writer, ns, child, persistedIds, effectiveMasters, packageMasters, layerIndexes);
            }
            writer.WriteEndElement();
        }
    }
}
