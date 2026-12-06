using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {

        private static readonly HashSet<string> SimpleWorksheetElements = new(StringComparer.Ordinal) {
            "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr",
            "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "mergeCells",
            "phoneticPr", "hyperlinks", "conditionalFormatting", "dataValidations", "printOptions",
            "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "cellWatches", "ignoredErrors", "tableParts"
        };

        private static bool CanWriteSimplePackage(IEnumerable<ExcelPartRef> actualParts, ExcelPartRef workbook,
            IEnumerable<ExcelPartRef> propertyParts, bool hasHyperlinks, bool hasExternalRelationships,
            bool hasDataPartReferences, out string? skipReason) {
            var properties = propertyParts.Where(part => part.Exists).ToArray();
            if (!HasOnlyExpectedChildParts(actualParts, properties.Append(workbook), "Package", out skipReason)
                || HasUnsupportedReferenceRelationships(hasHyperlinks, hasExternalRelationships, hasDataPartReferences,
                    allowHyperlinks: false, "Package", out skipReason)) return false;

            foreach (ExcelPartRef propertiesPart in properties) {
                string scope = "Package part '" + propertiesPart.Name + "'";
                if (!HasOnlyExpectedChildParts(propertiesPart.Parts.Select(pair => pair.Part), Array.Empty<ExcelPartRef>(), scope, out skipReason)
                    || HasUnsupportedReferenceRelationships(propertiesPart, allowHyperlinks: false, scope, out skipReason)) return false;
            }
            return true;
        }

        private static bool CanWriteSimpleWorksheet(ExcelPartRef worksheetPart, OfficeXmlNode worksheet, ExcelWorksheetGrid grid,
            out string? skipReason, bool allowDrawings = false, bool allowPivotTables = false) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            skipReason = null;

            ExcelPartRef[] tableDefinitionParts = worksheetPart.PartsOfKind(ExcelPartKind.Table).ToArray();
            var expectedWorksheetParts = new HashSet<ExcelPartRef>(tableDefinitionParts);
            ExcelPartRef drawings = worksheetPart.Drawings;
            if (allowDrawings && drawings.Exists) expectedWorksheetParts.Add(drawings);
            IEnumerable<ExcelPartRef> pivots = worksheetPart.PartsOfKind(ExcelPartKind.Pivot);
            if (allowPivotTables) expectedWorksheetParts.UnionWith(pivots);

            if (!HasOnlyExpectedChildParts(worksheetPart.Parts.Select(pair => pair.Part), expectedWorksheetParts, "Worksheet", out skipReason)
                || HasUnsupportedReferenceRelationships(worksheetPart, allowHyperlinks: true, "Worksheet", out skipReason)) return false;
            if (worksheetPart.FirstPartOfKind(ExcelPartKind.WorksheetComments).Exists) {
                skipReason = "Worksheet contains comments.";
                return false;
            }
            if (!allowDrawings && drawings.Exists) {
                skipReason = "Worksheet contains drawings.";
                return false;
            }
            if (!allowPivotTables && pivots.Any()) {
                skipReason = "Worksheet contains pivot tables.";
                return false;
            }
            if (worksheetPart.HasExternalRelationships) {
                skipReason = "Worksheet contains external relationships.";
                return false;
            }
            if (HasMiscellaneousPartChildren(worksheet)) {
                skipReason = "Worksheet contains miscellaneous XML outside the simple writer surface.";
                return false;
            }

            var attributes = new List<OfficeXmlAttribute>();
            OfficeXmlNode dimension = worksheet.Child(spreadsheet, "dimension");
            OfficeXmlNode columns = worksheet.Child(spreadsheet, "cols");
            if (worksheet.HasAttributes || grid.RootBesideVirtualRows.HasAttributes || columns.HasAttributes
                || HasUnsupportedFastSaveAttributes(dimension, attributes, DimensionAttributes)) {
                skipReason = "Worksheet contains attributes outside the simple writer surface.";
                return false;
            }
            foreach (OfficeXmlNode column in columns.Children(spreadsheet, "col")) {
                if (HasUnsupportedFastSaveAttributes(column, attributes, ColumnAttributes)) {
                    skipReason = "Worksheet contains column formatting outside the simple writer surface.";
                    return false;
                }
            }

            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (child.NamespaceId != spreadsheet || IsMaterializedUnknownElement(child)
                    || !SimpleWorksheetElements.Contains(child.LocalName) && !(allowDrawings && child.LocalName == "drawing")) {
                    skipReason = "Worksheet contains unsupported element '" + child.LocalName + "'.";
                    return false;
                }
                if (child.LocalName != "sheetData" && HasMaterializedUnknownDescendants(child)) {
                    skipReason = "Worksheet contains unknown Open XML elements.";
                    return false;
                }
            }

            OfficeXmlNode tableParts = worksheet.Child(spreadsheet, "tableParts");
            if (tableParts.Exists || tableDefinitionParts.Length > 0) {
                if (tableParts.NextSiblingNamed(spreadsheet, "tableParts").Exists) {
                    skipReason = "Worksheet contains multiple tableParts elements.";
                    return false;
                }

                var relationshipIds = new HashSet<string?>(tableDefinitionParts.Select(worksheetPart.GetIdOfPart), StringComparer.Ordinal);
                string[] worksheetTablePartIds = tableParts.Children(spreadsheet, "tablePart").ToList()
                    .Select(part => part.Attribute(OfficeXmlNamespaces.Relationships, "id"))
                    .Where(id => !string.IsNullOrEmpty(id)).Select(id => id!).ToArray();
                if (worksheetTablePartIds.Length != tableDefinitionParts.Length
                    || worksheetTablePartIds.Any(id => !relationshipIds.Contains(id))) {
                    skipReason = "Worksheet table relationships do not match tableParts entries.";
                    return false;
                }

                foreach (ExcelPartRef tablePart in tableDefinitionParts) {
                    OfficeXmlNode table = tablePart.Root;
                    if (table.IsNone || table.Attribute("ref") == null || table.Child(spreadsheet, "tableColumns").IsNone
                        || HasMaterializedUnknownDescendants(table)) {
                        skipReason = "Worksheet contains unsupported table metadata.";
                        return false;
                    }
                    string scope = "Worksheet table part '" + tablePart.Name + "'";
                    if (!HasOnlyExpectedChildParts(tablePart.Parts.Select(pair => pair.Part), Array.Empty<ExcelPartRef>(), scope, out skipReason)
                        || HasUnsupportedReferenceRelationships(tablePart, allowHyperlinks: false, scope, out skipReason)) return false;
                }
            }

            OfficeXmlNode hyperlinks = worksheet.Child(spreadsheet, "hyperlinks");
            if (hyperlinks.Exists) {
                var hyperlinkIds = new HashSet<string>(worksheetPart.Hyperlinks().Select(relationship => relationship.Id), StringComparer.Ordinal);
                foreach (OfficeXmlNode hyperlink in hyperlinks.Children(spreadsheet, "hyperlink")) {
                    string? id = hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    if (!string.IsNullOrEmpty(id) && !hyperlinkIds.Contains(id!)) {
                        skipReason = "Worksheet hyperlink relationships do not match hyperlink entries.";
                        return false;
                    }
                }
            }

            if (ExcelGridMarkup.ChildCount(grid.RootBesideVirtualRows) + grid.VirtualRowCount != grid.Rows.Count) {
                skipReason = "Worksheet contains sheetData children outside the simple writer surface.";
                return false;
            }

            foreach (ExcelGridRow row in grid.Rows) {
                // A row without markup has a row number, compact cells and nothing else.
                if (!row.IsVirtual && (row.CustomFormat == true || row.StyleIndex != null || HasUnsupportedFastSaveAttributes(row.Markup, attributes, RowAttributes))) {
                    skipReason = "Worksheet contains row formatting outside the simple writer surface.";
                    return false;
                }

                if (!row.IsVirtual && ExcelGridMarkup.ChildCount(row.Markup) != row.MarkupCellsBesideStoredFormulas.Count) {
                    skipReason = "Worksheet contains row children outside the simple writer surface.";
                    return false;
                }

                for (int index = 0; index < row.CompactCount; index++) {
                    if (row.CompactCellAt(index).ValueType is ExcelCellValueType.Date or ExcelCellValueType.Error) {
                        skipReason = "Worksheet contains an unsupported cell data type.";
                        return false;
                    }
                }

                foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas) {
                    if (HasUnsupportedFastSaveAttributes(cell.Markup, attributes, CellAttributes)) {
                        skipReason = "Worksheet contains cell attributes outside the simple writer surface.";
                        return false;
                    }
                    foreach (OfficeXmlNode child in cell.Markup.Children()) {
                        if (child.NamespaceId != OfficeXmlNamespaces.SpreadsheetML
                            || child.LocalName is not ("f" or "v" or "is")
                            || child.LocalName == "v" && child.HasAttributes) {
                            skipReason = "Worksheet contains unknown Open XML elements.";
                            return false;
                        }
                    }
                    var dataType = cell.ValueType;
                    if (dataType != null
                        && dataType != ExcelCellValueType.Number
                        && dataType != ExcelCellValueType.SharedString
                        && dataType != ExcelCellValueType.InlineString
                        && dataType != ExcelCellValueType.String
                        && dataType != ExcelCellValueType.Boolean) {
                        skipReason = "Worksheet contains unsupported cell data type '" + dataType.Value.ToString() + "'.";
                        return false;
                    }
                }
            }

            return true;
        }

        private static bool HasOnlyExpectedChildParts(
            IEnumerable<ExcelPartRef> parts,
            IEnumerable<ExcelPartRef> expectedParts,
            string scope,
            out string? skipReason) {
            var expected = new HashSet<ExcelPartRef>(expectedParts);
            foreach (ExcelPartRef child in parts) {
                if (!expected.Remove(child)) {
                    skipReason = scope + " contains an unsupported part '" + child.Name + "'.";
                    return false;
                }
            }

            if (expected.Count != 0) {
                skipReason = scope + " has package relationships that cannot be reproduced by the simple package writer.";
                return false;
            }

            skipReason = null;
            return true;
        }

        private static bool HasUnsupportedReferenceRelationships(ExcelPartRef part, bool allowHyperlinks,
            string scope, out string? skipReason) => HasUnsupportedReferenceRelationships(part.Hyperlinks().Any(),
                part.HasExternalRelationships, part.HasDataPartReferences, allowHyperlinks, scope, out skipReason);

        private static bool HasUnsupportedReferenceRelationships(
            bool hasHyperlinks, bool hasExternalRelationships, bool hasDataPartReferences, bool allowHyperlinks,
            string scope,
            out string? skipReason) {
            if (!allowHyperlinks && hasHyperlinks) {
                skipReason = scope + " contains hyperlink relationships outside the simple package writer surface.";
                return true;
            }

            if (hasExternalRelationships) {
                skipReason = scope + " contains external relationships outside the simple package writer surface.";
                return true;
            }

            if (hasDataPartReferences) {
                skipReason = scope + " contains data-part relationships outside the simple package writer surface.";
                return true;
            }

            skipReason = null;
            return false;
        }

        private static readonly HashSet<string> DimensionAttributes = new(StringComparer.Ordinal) { "ref" };
        private static readonly HashSet<string> RowAttributes = new(StringComparer.Ordinal) {
            "r", "hidden", "ht", "customHeight", "outlineLevel", "collapsed"
        };
        private static readonly HashSet<string> ColumnAttributes = new(StringComparer.Ordinal) {
            "min", "max", "width", "bestFit", "customWidth", "hidden", "style", "outlineLevel", "collapsed", "phonetic"
        };
        private static readonly HashSet<string> CellAttributes = new(StringComparer.Ordinal) { "r", "s", "t" };

        private static bool HasUnsupportedFastSaveAttributes(OfficeXmlNode node, List<OfficeXmlAttribute> attributes, ISet<string> allowed) {
            attributes.Clear();
            node.CollectAttributes(attributes);
            foreach (OfficeXmlAttribute attribute in attributes) {
                if (attribute.NamespaceUri.Length != 0 || !allowed.Contains(attribute.LocalName)) return true;
            }
            return false;
        }
    }
}
