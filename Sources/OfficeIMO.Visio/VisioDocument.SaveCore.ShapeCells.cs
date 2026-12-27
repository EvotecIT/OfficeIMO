using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {

        private void WriteRemainingModeledShapeCells(
            XmlWriter writer,
            string ns,
            VisioShape shape,
            bool isGroup,
            double width,
            double height,
            double locPinX,
            double locPinY,
            ISet<string> emittedTokens,
            IReadOnlyDictionary<string, string> persistedIds,
            IReadOnlyDictionary<string, int> layerIndexes) {
            foreach (string cellName in ShapeModeledCellOrder) {
                string token = GetModeledCellToken(cellName);
                if (emittedTokens.Add(token)) {
                    TryWriteModeledShapeCell(writer, ns, shape, cellName, isGroup, width, height, locPinX, locPinY, persistedIds, layerIndexes);
                }
            }
        }

        // A master definition is saved without the master its shapes came from, so there it also writes what they inherited.
        private bool _writingMasterDefinition;

        private bool WritesLineOrFillCell(bool isLocal) => isLocal || _writingMasterDefinition;

        // Inherited line and fill values stay inherited: a local copy would override the master,
        // style and theme with the values the loader resolved.
        private void WriteLineAndFillCells(XmlWriter writer, string ns, VisioShape shape) {
            if (WritesLineOrFillCell(shape.HasExplicitLineWeight)) {
                WriteCell(writer, ns, "LineWeight", shape.LineWeight);
            }

            if (WritesLineOrFillCell(shape.HasExplicitLinePattern || shape.SavedLinePattern != shape.LinePattern)) {
                WriteCell(writer, ns, "LinePattern", shape.SavedLinePattern);
            }

            if (WritesLineOrFillCell(shape.HasExplicitLineColor)) {
                WriteCellValue(writer, ns, "LineColor", shape.LineColor.ToVisioHex());
            }

            if (WritesLineOrFillCell(shape.HasExplicitFillPattern)) {
                WriteCell(writer, ns, "FillPattern", shape.FillPattern);
            }

            if (WritesLineOrFillCell(shape.HasExplicitFillColor)) {
                WriteCellValue(writer, ns, "FillForegnd", shape.FillColor.ToVisioHex());
            }
        }

        private static void WriteShapeLayoutCells(XmlWriter writer, string ns, VisioShape shape) {
            if (shape.PlacementStyle.HasValue) {
                WriteCell(writer, ns, "ShapePlaceStyle", (int)shape.PlacementStyle.Value);
            }

            if (shape.PlacementFlip.HasValue) {
                WriteCell(writer, ns, "ShapePlaceFlip", (int)shape.PlacementFlip.Value);
            }

            if (shape.PlowCode.HasValue) {
                WriteCell(writer, ns, "ShapePlowCode", (int)shape.PlowCode.Value);
            }

            if (shape.AllowPlacementOnTop.HasValue) {
                WriteCell(writer, ns, "ShapePermeablePlace", shape.AllowPlacementOnTop.Value ? 1 : 0, "BOOL", null);
            }

            if (shape.AllowHorizontalConnectorRoutingThrough.HasValue) {
                WriteCell(writer, ns, "ShapePermeableX", shape.AllowHorizontalConnectorRoutingThrough.Value ? 1 : 0, "BOOL", null);
            }

            if (shape.AllowVerticalConnectorRoutingThrough.HasValue) {
                WriteCell(writer, ns, "ShapePermeableY", shape.AllowVerticalConnectorRoutingThrough.Value ? 1 : 0, "BOOL", null);
            }

            if (shape.CanSplitShapes.HasValue) {
                WriteCell(writer, ns, "ShapeSplit", shape.CanSplitShapes.Value ? 1 : 0);
            }

            if (shape.CanBeSplit.HasValue) {
                WriteCell(writer, ns, "ShapeSplittable", shape.CanBeSplit.Value ? 1 : 0);
            }
        }

        private bool TryWriteModeledShapeCell(
            XmlWriter writer,
            string ns,
            VisioShape shape,
            string cellName,
            bool isGroup,
            double width,
            double height,
            double locPinX,
            double locPinY,
            IReadOnlyDictionary<string, string> persistedIds,
            IReadOnlyDictionary<string, int> layerIndexes) {
            switch (cellName) {
                case "PinX":
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "PinX", shape.PinXInches);
                    return true;
                case "PinY":
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "PinY", shape.PinYInches);
                    return true;
                case "Width":
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "Width", width);
                    return true;
                case "Height":
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "Height", height);
                    return true;
                case "LocPinX":
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "LocPinX", locPinX);
                    return true;
                case "LocPinY":
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "LocPinY", locPinY);
                    return true;
                case "Angle":
                    WriteFrameCell(writer, ns, shape.NativeFrameCells, "Angle", shape.Angle);
                    return true;
                case "LineWeight":
                    if (WritesLineOrFillCell(shape.HasExplicitLineWeight)) {
                        WriteCell(writer, ns, "LineWeight", shape.LineWeight);
                    }
                    return true;
                case "LinePattern":
                    if (WritesLineOrFillCell(shape.HasExplicitLinePattern || shape.SavedLinePattern != shape.LinePattern)) {
                        WriteCell(writer, ns, "LinePattern", shape.SavedLinePattern);
                    }
                    return true;
                case "LineColor":
                    if (WritesLineOrFillCell(shape.HasExplicitLineColor)) {
                        WriteCellValue(writer, ns, "LineColor", shape.LineColor.ToVisioHex());
                    }
                    return true;
                case "FillPattern":
                    if (WritesLineOrFillCell(shape.HasExplicitFillPattern)) {
                        WriteCell(writer, ns, "FillPattern", shape.FillPattern);
                    }
                    return true;
                case "FillForegnd":
                    if (WritesLineOrFillCell(shape.HasExplicitFillColor)) {
                        WriteCellValue(writer, ns, "FillForegnd", shape.FillColor.ToVisioHex());
                    }
                    return true;
                case "ObjType":
                    if (!isGroup) {
                        WriteCell(writer, ns, "ObjType", 1);
                    }
                    return true;
                case "LeftMargin":
                    if (shape.TextStyle?.LeftMarginInches.HasValue == true) {
                        WriteCell(writer, ns, "LeftMargin", shape.TextStyle.LeftMarginInches.Value);
                    }
                    return true;
                case "RightMargin":
                    if (shape.TextStyle?.RightMarginInches.HasValue == true) {
                        WriteCell(writer, ns, "RightMargin", shape.TextStyle.RightMarginInches.Value);
                    }
                    return true;
                case "TopMargin":
                    if (shape.TextStyle?.TopMarginInches.HasValue == true) {
                        WriteCell(writer, ns, "TopMargin", shape.TextStyle.TopMarginInches.Value);
                    }
                    return true;
                case "BottomMargin":
                    if (shape.TextStyle?.BottomMarginInches.HasValue == true) {
                        WriteCell(writer, ns, "BottomMargin", shape.TextStyle.BottomMarginInches.Value);
                    }
                    return true;
                case "VerticalAlign":
                    if (shape.TextStyle?.VerticalAlignment.HasValue == true) {
                        WriteCell(writer, ns, "VerticalAlign", (int)shape.TextStyle.VerticalAlignment.Value);
                    }
                    return true;
                case "TextBkgnd":
                    WriteTextBackgroundColorCell(writer, ns, shape.TextStyle);
                    return true;
                case "TextBkgndTrans":
                    WriteTextBackgroundTransparencyCell(writer, ns, shape.TextStyle);
                    return true;
                case "TxtPinX":
                    if (shape.TextStyle?.TextPinXInches.HasValue == true) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "TxtPinX", shape.TextStyle.TextPinXInches.Value);
                    }
                    return true;
                case "TxtPinY":
                    if (shape.TextStyle?.TextPinYInches.HasValue == true) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "TxtPinY", shape.TextStyle.TextPinYInches.Value);
                    }
                    return true;
                case "TxtWidth":
                    if (shape.TextStyle?.TextWidthInches.HasValue == true) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "TxtWidth", shape.TextStyle.TextWidthInches.Value);
                    }
                    return true;
                case "TxtHeight":
                    if (shape.TextStyle?.TextHeightInches.HasValue == true) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "TxtHeight", shape.TextStyle.TextHeightInches.Value);
                    }
                    return true;
                case "TxtLocPinX":
                    if (shape.TextStyle?.TextLocPinXInches.HasValue == true) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "TxtLocPinX", shape.TextStyle.TextLocPinXInches.Value);
                    }
                    return true;
                case "TxtLocPinY":
                    if (shape.TextStyle?.TextLocPinYInches.HasValue == true) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "TxtLocPinY", shape.TextStyle.TextLocPinYInches.Value);
                    }
                    return true;
                case "TxtAngle":
                    if (shape.TextStyle?.TextAngle.HasValue == true) {
                        WriteFrameCell(writer, ns, shape.NativeFrameCells, "TxtAngle", shape.TextStyle.TextAngle.Value);
                    }
                    return true;
                case "LayerMember":
                    WriteLayerMemberCell(writer, ns, shape.LayerNames, layerIndexes, shape.NativeLayerMembership);
                    return true;
                case "Relationships":
                    WriteRelationshipCell(writer, ns, shape, persistedIds);
                    return true;
                case "ShapePlaceStyle":
                    if (shape.PlacementStyle.HasValue) {
                        WriteCell(writer, ns, "ShapePlaceStyle", (int)shape.PlacementStyle.Value);
                    }
                    return true;
                case "ShapePlaceFlip":
                    if (shape.PlacementFlip.HasValue) {
                        WriteCell(writer, ns, "ShapePlaceFlip", (int)shape.PlacementFlip.Value);
                    }
                    return true;
                case "ShapePlowCode":
                    if (shape.PlowCode.HasValue) {
                        WriteCell(writer, ns, "ShapePlowCode", (int)shape.PlowCode.Value);
                    }
                    return true;
                case "ShapePermeablePlace":
                    if (shape.AllowPlacementOnTop.HasValue) {
                        WriteCell(writer, ns, "ShapePermeablePlace", shape.AllowPlacementOnTop.Value ? 1 : 0, "BOOL", null);
                    }
                    return true;
                case "ShapePermeableX":
                    if (shape.AllowHorizontalConnectorRoutingThrough.HasValue) {
                        WriteCell(writer, ns, "ShapePermeableX", shape.AllowHorizontalConnectorRoutingThrough.Value ? 1 : 0, "BOOL", null);
                    }
                    return true;
                case "ShapePermeableY":
                    if (shape.AllowVerticalConnectorRoutingThrough.HasValue) {
                        WriteCell(writer, ns, "ShapePermeableY", shape.AllowVerticalConnectorRoutingThrough.Value ? 1 : 0, "BOOL", null);
                    }
                    return true;
                case "ShapeSplit":
                    if (shape.CanSplitShapes.HasValue) {
                        WriteCell(writer, ns, "ShapeSplit", shape.CanSplitShapes.Value ? 1 : 0);
                    }
                    return true;
                case "ShapeSplittable":
                    if (shape.CanBeSplit.HasValue) {
                        WriteCell(writer, ns, "ShapeSplittable", shape.CanBeSplit.Value ? 1 : 0);
                    }
                    return true;
                default:
                    if (TryWriteProtectionCell(writer, ns, shape.Protection, cellName)) {
                        return true;
                    }

                    return false;
            }
        }

        private static bool HasAnyShapeTransformCellTokens(ISet<string> emittedTokens) {
            foreach (string cellName in ShapeTransformCellNames) {
                if (emittedTokens.Contains($"Cell:{cellName}")) {
                    return true;
                }
            }

            return false;
        }

        private static void MarkShapeTransformCellTokens(ISet<string> emittedTokens) {
            foreach (string cellName in ShapeTransformCellNames) {
                emittedTokens.Add($"Cell:{cellName}");
            }
        }

        private static void WriteRelationshipCell(XmlWriter writer, string ns, VisioShape shape, IReadOnlyDictionary<string, string> persistedIds) {
            string? formula = BuildRelationshipFormula(shape, persistedIds) ?? shape.RelationshipsFormula;
            if (string.IsNullOrWhiteSpace(formula) && string.IsNullOrWhiteSpace(shape.RelationshipsValue)) {
                return;
            }

            writer.WriteStartElement("Cell", ns);
            writer.WriteAttributeString("N", "Relationships");
            writer.WriteAttributeString("V", string.IsNullOrWhiteSpace(shape.RelationshipsValue) ? "0" : shape.RelationshipsValue);
            if (!string.IsNullOrWhiteSpace(formula)) {
                writer.WriteAttributeString("F", formula);
            }

            writer.WriteEndElement();
        }

        private static void WriteProtectionCells(XmlWriter writer, string ns, VisioProtection protection) {
            foreach (string cellName in VisioProtection.CellNames) {
                TryWriteProtectionCell(writer, ns, protection, cellName);
            }
        }

        private static bool TryWriteProtectionCell(XmlWriter writer, string ns, VisioProtection protection, string cellName) {
            if (!protection.TryGetCellValue(cellName, out bool? value)) {
                return false;
            }

            if (value.HasValue) {
                WriteCell(writer, ns, cellName, value.Value ? 1 : 0);
            }

            return true;
        }

        private static string? BuildRelationshipFormula(VisioShape shape, IReadOnlyDictionary<string, string> persistedIds) {
            List<string> dependencies = new();
            foreach (string memberId in shape.ContainerMemberIds.Where(id => !string.IsNullOrWhiteSpace(id)).Distinct(StringComparer.OrdinalIgnoreCase)) {
                dependencies.Add($"DEPENDSON(1,Sheet.{GetPersistedId(persistedIds, memberId)}!SheetRef())");
            }

            foreach (string ownerId in shape.ContainerOwnerIds.Where(id => !string.IsNullOrWhiteSpace(id)).Distinct(StringComparer.OrdinalIgnoreCase)) {
                dependencies.Add($"DEPENDSON(4,Sheet.{GetPersistedId(persistedIds, ownerId)}!SheetRef())");
            }

            return dependencies.Count == 0 ? null : $"SUM({string.Join(",", dependencies)})";
        }
    }
}
