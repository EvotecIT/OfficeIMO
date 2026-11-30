using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Xml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {

        private static bool CanWriteSimplePackage(SpreadsheetDocument document, WorkbookPart workbookPart, out string? skipReason) {
            var expectedPackageParts = new HashSet<OpenXmlPart> { workbookPart };
            if (document.CoreFilePropertiesPart != null) {
                expectedPackageParts.Add(document.CoreFilePropertiesPart);
            }
            if (document.ExtendedFilePropertiesPart != null) {
                expectedPackageParts.Add(document.ExtendedFilePropertiesPart);
            }
            if (document.CustomFilePropertiesPart != null) {
                expectedPackageParts.Add(document.CustomFilePropertiesPart);
            }

            if (!HasOnlyExpectedChildParts(document, expectedPackageParts, "Package", out skipReason)
                || HasUnsupportedReferenceRelationships(document, allowHyperlinks: false, "Package", out skipReason)) {
                return false;
            }

            foreach (OpenXmlPart propertiesPart in expectedPackageParts.Where(static part => part is not WorkbookPart)) {
                if (!HasOnlyExpectedChildParts(propertiesPart, Array.Empty<OpenXmlPart>(), "Package part '" + propertiesPart.Uri + "'", out skipReason)
                    || HasUnsupportedReferenceRelationships(propertiesPart, allowHyperlinks: false, "Package part '" + propertiesPart.Uri + "'", out skipReason)) {
                    return false;
                }
            }

            return true;
        }

        private static bool CanWriteSimpleWorksheet(WorksheetPart worksheetPart, Worksheet worksheet, ExcelWorksheetGrid grid, out string? skipReason, bool allowDrawings = false, bool allowPivotTables = false) {
            skipReason = null;

            var expectedWorksheetParts = new HashSet<OpenXmlPart>(worksheetPart.TableDefinitionParts);
            if (allowDrawings && worksheetPart.DrawingsPart != null) {
                expectedWorksheetParts.Add(worksheetPart.DrawingsPart);
            }
            if (allowPivotTables) {
                foreach (PivotTablePart pivotTablePart in worksheetPart.PivotTableParts) {
                    expectedWorksheetParts.Add(pivotTablePart);
                }
            }

            if (!HasOnlyExpectedChildParts(worksheetPart, expectedWorksheetParts, "Worksheet", out skipReason)
                || HasUnsupportedReferenceRelationships(worksheetPart, allowHyperlinks: true, "Worksheet", out skipReason)) {
                return false;
            }

            if (worksheetPart.WorksheetCommentsPart != null) {
                skipReason = "Worksheet contains comments.";
                return false;
            }

            if (!allowDrawings && worksheetPart.DrawingsPart != null) {
                skipReason = "Worksheet contains drawings.";
                return false;
            }

            if (!allowPivotTables && worksheetPart.PivotTableParts.Any()) {
                skipReason = "Worksheet contains pivot tables.";
                return false;
            }

            if (worksheetPart.ExternalRelationships.Any()) {
                skipReason = "Worksheet contains external relationships.";
                return false;
            }

            foreach (var child in worksheet.ChildElements) {
                if (child is not SheetProperties
                    && child is not SheetDimension
                    && child is not SheetViews
                    && child is not SheetFormatProperties
                    && child is not Columns
                    && child is not SheetData
                    && child is not SheetCalculationProperties
                    && child is not SheetProtection
                    && child is not DocumentFormat.OpenXml.Spreadsheet.ProtectedRanges
                    && child is not Scenarios
                    && child is not AutoFilter
                    && child is not SortState
                    && child is not MergeCells
                    && child is not PhoneticProperties
                    && child is not Hyperlinks
                    && child is not DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatting
                    && child is not DataValidations
                    && child is not PrintOptions
                    && child is not PageMargins
                    && child is not PageSetup
                    && child is not HeaderFooter
                    && child is not RowBreaks
                    && child is not ColumnBreaks
                    && child is not CellWatches
                    && child is not DocumentFormat.OpenXml.Spreadsheet.IgnoredErrors
                    && (!allowDrawings || child is not DocumentFormat.OpenXml.Spreadsheet.Drawing)
                    && child is not TableParts) {
                    skipReason = "Worksheet contains unsupported element '" + child.LocalName + "'.";
                    return false;
                }

                if (child is not SheetData
                    && child.Descendants<DocumentFormat.OpenXml.OpenXmlUnknownElement>().Any()) {
                    skipReason = "Worksheet contains unknown Open XML elements.";
                    return false;
                }
            }

            var tableParts = worksheet.GetFirstChild<TableParts>();
            bool hasTableDefinitionParts = worksheetPart.TableDefinitionParts.Any();
            if (tableParts != null || hasTableDefinitionParts) {
                if (tableParts != null && worksheet.Elements<TableParts>().Skip(1).Any()) {
                    skipReason = "Worksheet contains multiple tableParts elements.";
                    return false;
                }

                var tableDefinitionParts = worksheetPart.TableDefinitionParts.ToList();
                var relationshipIds = new HashSet<string>(tableDefinitionParts.Select(worksheetPart.GetIdOfPart), StringComparer.Ordinal);
                var worksheetTablePartIds = tableParts == null
                    ? new List<string>()
                    : tableParts.Elements<TablePart>()
                        .Select(part => part.Id?.Value)
                        .Where(id => !string.IsNullOrEmpty(id))
                        .Select(id => id!)
                        .ToList();

                if (worksheetTablePartIds.Count != tableDefinitionParts.Count
                    || worksheetTablePartIds.Any(id => !relationshipIds.Contains(id))) {
                    skipReason = "Worksheet table relationships do not match tableParts entries.";
                    return false;
                }

                foreach (var tableDefinitionPart in tableDefinitionParts) {
                    var table = tableDefinitionPart.Table;
                    if (table == null
                        || table.Reference == null
                        || table.TableColumns == null
                        || table.Descendants<DocumentFormat.OpenXml.OpenXmlUnknownElement>().Any()) {
                        skipReason = "Worksheet contains unsupported table metadata.";
                        return false;
                    }

                    if (!HasOnlyExpectedChildParts(tableDefinitionPart, Array.Empty<OpenXmlPart>(), "Worksheet table part '" + tableDefinitionPart.Uri + "'", out skipReason)
                        || HasUnsupportedReferenceRelationships(tableDefinitionPart, allowHyperlinks: false, "Worksheet table part '" + tableDefinitionPart.Uri + "'", out skipReason)) {
                        return false;
                    }
                }
            }

            var hyperlinks = worksheet.GetFirstChild<Hyperlinks>();
            bool hasHyperlinkRelationships = worksheetPart.HyperlinkRelationships.Any();
            if (hyperlinks != null || hasHyperlinkRelationships) {
                var hyperlinkRelationships = worksheetPart.HyperlinkRelationships.ToList();
                var hyperlinkIds = new HashSet<string>(hyperlinkRelationships.Select(relationship => relationship.Id), StringComparer.Ordinal);
                if (hyperlinks != null) {
                    foreach (var hyperlink in hyperlinks.Elements<Hyperlink>()) {
                        string? relationshipId = hyperlink.Id?.Value;
                        if (!string.IsNullOrEmpty(relationshipId) && !hyperlinkIds.Contains(relationshipId!)) {
                            skipReason = "Worksheet hyperlink relationships do not match hyperlink entries.";
                            return false;
                        }
                    }
                }
            }

            if (ExcelGridMarkup.ChildCount(grid.Root) != grid.Rows.Count) {
                skipReason = "Worksheet contains sheetData children outside the simple writer surface.";
                return false;
            }

            foreach (ExcelGridRow row in grid.Rows) {
                if (!IsSimpleRow(row)) {
                    skipReason = "Worksheet contains row formatting outside the simple writer surface.";
                    return false;
                }

                if (ExcelGridMarkup.ChildCount(row.Markup) != row.MarkupCells.Count) {
                    skipReason = "Worksheet contains row children outside the simple writer surface.";
                    return false;
                }

                for (int index = 0; index < row.CompactCount; index++) {
                    if (row.CompactCellAt(index).ValueType is ExcelCellValueType.Date or ExcelCellValueType.Error) {
                        skipReason = "Worksheet contains an unsupported cell data type.";
                        return false;
                    }
                }

                foreach (ExcelGridCell cell in row.MarkupCells) {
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
            OpenXmlPartContainer container,
            IEnumerable<OpenXmlPart> expectedParts,
            string scope,
            out string? skipReason) {
            var expected = new HashSet<OpenXmlPart>(expectedParts);
            foreach (IdPartPair child in container.Parts) {
                if (!expected.Remove(child.OpenXmlPart)) {
                    skipReason = scope + " contains an unsupported part '" + child.OpenXmlPart.Uri + "'.";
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

        private static bool HasUnsupportedReferenceRelationships(
            OpenXmlPartContainer container,
            bool allowHyperlinks,
            string scope,
            out string? skipReason) {
            if (!allowHyperlinks && container.HyperlinkRelationships.Any()) {
                skipReason = scope + " contains hyperlink relationships outside the simple package writer surface.";
                return true;
            }

            if (container.ExternalRelationships.Any()) {
                skipReason = scope + " contains external relationships outside the simple package writer surface.";
                return true;
            }

            if (container.DataPartReferenceRelationships.Any()) {
                skipReason = scope + " contains data-part relationships outside the simple package writer surface.";
                return true;
            }

            skipReason = null;
            return false;
        }

        private static bool IsSimpleRow(ExcelGridRow row) {
            foreach (var attribute in row.Markup.Attributes()) {
                if (!string.Equals(attribute.LocalName, "r", StringComparison.Ordinal)
                    && !string.Equals(attribute.LocalName, "hidden", StringComparison.Ordinal)
                    && !string.Equals(attribute.LocalName, "ht", StringComparison.Ordinal)
                    && !string.Equals(attribute.LocalName, "customHeight", StringComparison.Ordinal)
                    && !string.Equals(attribute.LocalName, "outlineLevel", StringComparison.Ordinal)
                    && !string.Equals(attribute.LocalName, "collapsed", StringComparison.Ordinal)) {
                    return false;
                }
            }

            return row.CustomFormat != true && row.StyleIndex == null;
        }
    }
}
