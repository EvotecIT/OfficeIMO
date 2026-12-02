using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // Worksheet children that describe the sheet's layout and printing rather than its cell data. A values copy writes
        // the cells itself and carries these over, so the copy keeps its widths, frozen panes, merged ranges, rules and
        // page setup. Relationship-backed features (drawings, comments, hyperlinks) and filters stay package-mode only.
        private static bool IsValuesCopyLayoutElement(OfficeXmlNode element) =>
            element.NamespaceId == OfficeXmlNamespaces.SpreadsheetML && IsValuesCopyLayoutElementName(element.LocalName);

        private static bool IsValuesCopyLayoutElementName(string localName) => localName is
            "sheetPr" or "sheetViews" or "sheetFormatPr" or "cols" or "mergeCells" or "conditionalFormatting"
            or "dataValidations" or "printOptions" or "pageMargins" or "pageSetup" or "headerFooter" or "rowBreaks"
            or "colBreaks";

        // Row attributes that carry layout. Cell spans and the row index belong to the cells the values copy wrote.
        private static readonly string[] ValuesCopyRowLayoutAttributes = {
            "s", "customFormat", "ht", "hidden", "customHeight", "outlineLevel", "collapsed", "thickTop", "thickBot"
        };

        // The sheet-local built-in names that belong to a worksheet's print settings.
        private static readonly string[] CopiedPrintDefinedNames = { "_xlnm.Print_Area", "_xlnm.Print_Titles" };

        /// <summary>
        /// Copies the source worksheet's layout onto a sheet filled by a values copy: sheet properties and views, default
        /// sizes, column definitions, row heights and visibility, merged cells, conditional formats, data validations and
        /// print settings. Column, row and conditional-format styles are mapped into this workbook's stylesheet.
        /// </summary>
        /// <returns>The style maps, which the copied tables' differential formats also use.</returns>
        private WorksheetStyleCopyMap CopyWorksheetLayoutForValuesCopy(ExcelDocument sourceDocument, ExcelSheet sourceSheet, ExcelSheet targetSheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef sourcePart = ExcelPartRef.Worksheet(sourceSheet);
            WorksheetLayoutSnapshot layout = ReadWorksheetLayout(sourcePart);
            bool crossWorkbook = !ReferenceEquals(sourceDocument, this);
            bool needsStyles = crossWorkbook && (layout.UsesStyles || sourcePart.PartsOfKind(ExcelPartKind.Table).Any());
            if (layout.Elements.Count == 0 && layout.Rows.Count == 0 && !needsStyles) {
                return WorksheetStyleCopyMap.Empty;
            }

            return Locking.ExecuteWrite(EnsureLock(), () => {
                OfficeXmlNode worksheet = targetSheet.WorksheetMetadataRoot;
                var styles = crossWorkbook ? PrepareCopiedWorksheetStyles(sourceDocument, needsStyles) : default;
                WorksheetStyleCopyMap styleMap = styles.Map ?? WorksheetStyleCopyMap.Empty;

                bool? targetTabSelected = worksheet.Child(ns, "sheetViews").Child(ns, "sheetView").BooleanAttribute("tabSelected");
                foreach (OfficeXmlNode element in layout.Elements) {
                    string name = element.LocalName;
                    foreach (OfficeXmlNode existing in worksheet.Children(ns, name).ToList()) {
                        existing.Remove();
                    }
                }

                foreach (OfficeXmlNode element in layout.Elements) {
                    switch (element.LocalName) {
                        case "sheetPr":
                            // A code name binds the sheet to a VBA module that a values copy does not bring along.
                            element.SetAttribute("codeName", null);
                            element.SetAttribute("filterMode", null);
                            break;
                        case "cols":
                            foreach (OfficeXmlNode column in element.Children(ns, "col").ToList()) {
                                if (ReadCopiedStyleIndex(column.Attribute("style")) is uint index && styleMap.CellFormats.TryGetValue(index, out uint mapped)) {
                                    column.SetUInt32Attribute("style", mapped);
                                }
                            }
                            break;
                        case "pageSetup":
                            // Printer settings are a related part that is not copied.
                            element.SetAttribute(OfficeXmlNamespaces.Relationships, "id", null);
                            break;
                    }

                    worksheet.Append(element);
                }

                // Library-created columns that follow the default width keep following it in the copy. Only a loaded
                // source can hold such columns, so a streamed source is not loaded for this.
                if (sourcePart.IsRootLoaded) {
                    CarryDefaultWidthColumns(sourceDocument, sourcePart.Root, worksheet);
                }

                if (styles.SourceColors is { } sourceColors && styles.TargetColors is { } targetColors) {
                    BindCopiedSheetViewsToWorkbookViews(worksheet);
                    BindCopiedWorksheetColors(worksheet, sourceColors, targetColors);
                }

                // The new sheet keeps the tab selection it was created with, whatever the source had.
                bool firstView = true;
                foreach (OfficeXmlNode view in worksheet.Child(ns, "sheetViews").Children(ns, "sheetView").ToList()) {
                    view.SetBooleanAttribute("tabSelected", firstView ? targetTabSelected : null);
                    firstView = false;
                }

                RemapCopiedWorksheetDifferentialFormats(worksheet, styleMap.DifferentialFormats);
                ApplyCopiedRowLayout(targetSheet.GetOrCreateSheetData(), layout.Rows, styleMap.CellFormats);
                targetSheet.EnsureWorksheetElementOrder(save: false);
                targetSheet.SaveWorksheetMetadata();
                return styleMap;
            });
        }

        /// <summary>
        /// Keeps a copied worksheet's views pointing at workbook views this workbook has. A sheet view belongs to the
        /// workbook view with its <c>workbookViewId</c>, so views for workbook windows the target lacks are dropped.
        /// When none of the copied views belongs to the first workbook view, the first copied view is bound to it so the
        /// sheet keeps its panes and zoom in the main window.
        /// </summary>
        private void BindCopiedSheetViewsToWorkbookViews(OfficeXmlNode worksheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode views = worksheet.Child(ns, "sheetViews");
            if (views.IsNone) {
                return;
            }

            uint workbookViewCount = (uint)Math.Max(1, ExcelPartRef.Workbook(this).Root
                .Child(ns, "bookViews").Children(ns, "workbookView").Count);
            var bound = new HashSet<uint>();
            OfficeXmlNode firstUnbound = default;
            foreach (OfficeXmlNode view in views.Children(ns, "sheetView").ToList()) {
                uint id = view.UInt32Attribute("workbookViewId") ?? 0U;
                if (id < workbookViewCount && bound.Add(id)) {
                    continue;
                }

                view.Remove();
                if (firstUnbound.IsNone) firstUnbound = view;
            }

            if (!bound.Contains(0U) && firstUnbound.Exists) {
                firstUnbound.SetUInt32Attribute("workbookViewId", 0U);
                views.InsertBefore(firstUnbound, views.FirstChild);
            }

            if (views.Child(ns, "sheetView").IsNone) {
                views.Remove();
            }
        }

        /// <summary>
        /// Gives a worksheet copied from another workbook the source's tab, color-scale and data-bar colors where the
        /// target's theme or palette would show its theme and indexed colors differently. Cell data carries no colors.
        /// </summary>
        private static void BindCopiedWorksheetColors(OfficeXmlNode worksheet, WorkbookStyleColorResolver sourceColors, WorkbookStyleColorResolver targetColors) =>
            sourceColors.BindWorksheetColors(worksheet, targetColors);

        private static void ApplyCopiedRowLayout(ExcelWorksheetGrid grid, IReadOnlyList<ExcelGridRow> sourceRows, IReadOnlyDictionary<uint, uint> cellFormatMap) {
            foreach (ExcelGridRow sourceRow in sourceRows) {
                if (sourceRow.RowIndex is not uint index || index == 0) continue;
                ExcelGridRow target = grid.GetOrCreateRow(checked((int)index), out _);
                foreach (OfficeXmlAttribute attribute in sourceRow.Markup.Attributes()) {
                    if (attribute.NamespaceUri.Length == 0 && attribute.LocalName != "r") {
                        target.Markup.SetAttribute(attribute.LocalName, attribute.Value);
                    }
                }
                if (!sourceRow.Markup.HasAttribute("s")) {
                    target.StyleIndex = null;
                } else if (sourceRow.StyleIndex is uint styleIndex && cellFormatMap.TryGetValue(styleIndex, out uint mapped)) {
                    target.StyleIndex = mapped;
                }
            }
        }

        private static WorksheetLayoutSnapshot ReadWorksheetLayout(ExcelPartRef part) {
            var layout = new WorksheetLayoutSnapshot();
            if (part.IsRootLoaded) {
                foreach (OfficeXmlNode child in part.Root.Children().ToList()) {
                    if (IsValuesCopyLayoutElement(child)) {
                        layout.Add(child.Clone());
                    }
                }
                if (ExcelSheet.TryGetLoadedGrid(part, out ExcelWorksheetGrid grid)) {
                    int previousRowIndex = 0;
                    foreach (ExcelGridRow row in grid.Rows) {
                        int rowIndex = ExcelWorksheetCoordinates.GetRowIndex(row.Markup, ref previousRowIndex);
                        layout.AddRow(rowIndex > 0 ? (uint)rowIndex : null, row.Markup.Attributes());
                    }
                    return layout;
                }
                // The part can have its metadata loaded without an attached grid.
                // Read the row layout from its stream in that case.
                ReadStreamedLayoutRows(part, layout, includeMetadata: false);
                return layout;
            }

            ReadStreamedLayoutRows(part, layout, includeMetadata: true);
            return layout;
        }

        private static void ReadStreamedLayoutRows(ExcelPartRef part, WorksheetLayoutSnapshot layout, bool includeMetadata) {
            using Stream stream = part.OpenRead();
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null
            });
            int previousRow = 0;
            bool hasCurrent = reader.Read();
            while (hasCurrent) {
                if (reader.NodeType != XmlNodeType.Element) {
                    hasCurrent = reader.Read();
                    continue;
                }

                if (includeMetadata && reader.Depth == 1 && IsSpreadsheetElement(reader) && IsValuesCopyLayoutElementName(reader.LocalName)) {
                    layout.Add(ExcelGridMarkup.Parse(reader.ReadOuterXml()));
                    // Reading the element leaves the reader on the node after it.
                    hasCurrent = !reader.EOF;
                    continue;
                }

                if (reader.Depth == 2 && reader.LocalName == "row" && IsSpreadsheetElement(reader)) {
                    OfficeXmlAttribute[] attributes = ReadElementAttributes(reader);
                    string? index = attributes.FirstOrDefault(attribute => attribute.LocalName == "r" && attribute.NamespaceUri.Length == 0).Value;
                    bool explicitIndex = int.TryParse(index, out int rowIndex) && rowIndex > 0;
                    if (!explicitIndex && !reader.IsEmptyElement) {
                        // An omitted index follows the reader's rule: use a child reference, or the next row.
                        while ((hasCurrent = reader.Read()) && reader.Depth > 2) {
                            if (reader.NodeType == XmlNodeType.Element && reader.Depth == 3 && reader.LocalName == "c" && IsSpreadsheetElement(reader)) {
                                string? reference = reader.GetAttribute("r");
                                if (ExcelA1.TryParseCellReferenceFast(reference, out rowIndex, out _) && rowIndex > 0) break;
                            }
                        }
                    }
                    if (!explicitIndex && rowIndex <= 0) rowIndex = checked(previousRow + 1);
                    previousRow = rowIndex;
                    layout.AddRow((uint)rowIndex, attributes);
                }
                hasCurrent = reader.Read();
            }
        }

        private static bool IsSpreadsheetElement(XmlReader reader) =>
            OfficeXmlNamespaces.TryGetKnownId(reader.NamespaceURI, out int namespaceId) && namespaceId == OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>The attributes of the element the reader is on, without namespace declarations.</summary>
        private static OfficeXmlAttribute[] ReadElementAttributes(XmlReader reader) {
            var attributes = new List<OfficeXmlAttribute>(reader.AttributeCount);
            for (bool hasAttribute = reader.MoveToFirstAttribute(); hasAttribute; hasAttribute = reader.MoveToNextAttribute()) {
                if (reader.NamespaceURI == "http://www.w3.org/2000/xmlns/") continue;
                attributes.Add(new OfficeXmlAttribute(reader.NamespaceURI, reader.LocalName, reader.Value));
            }

            reader.MoveToElement();
            return attributes.ToArray();
        }

        /// <summary>
        /// Copies the source worksheet's print area and print titles to the copied worksheet, pointing references to copied
        /// sheets at their new names.
        /// </summary>
        private void CopyPrintDefinedNamesFromSource(
            ExcelDocument sourceDocument,
            string sourceSheetName,
            ExcelSheet targetSheet,
            IReadOnlyDictionary<string, string> sheetNameMap,
            IReadOnlyDictionary<string, string>? tableNameMap = null,
            IReadOnlyDictionary<int, int>? externalReferenceMap = null) {
            IReadOnlyList<OfficeXmlNode> printNames = GetSourcePrintDefinedNames(sourceDocument, sourceSheetName);
            if (printNames.Count == 0) {
                return;
            }

            Locking.ExecuteWrite(EnsureLock(), () => {
                ushort targetPosition = GetSheetPositionIndex(targetSheet);
                ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
                OfficeXmlNode targetNames = GetOrCreateWorkbookDefinedNames(workbookPart);
                foreach (OfficeXmlNode sourceName in printNames) {
                    string? sourceNameText = sourceName.Attribute("name");
                    foreach (OfficeXmlNode existing in targetNames.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName").ToList()
                        .Where(name => name.UInt32Attribute("localSheetId") == targetPosition
                            && string.Equals(name.Attribute("name"), sourceNameText, StringComparison.OrdinalIgnoreCase))
                        .ToList()) {
                        existing.Remove();
                    }

                    OfficeXmlNode copy = sourceName.Clone();
                    copy.SetUInt32Attribute("localSheetId", targetPosition);
                    copy.SetInnerText(RewriteCopiedFormula(copy.InnerText, sheetNameMap, tableNameMap, externalReferenceMap));

                    targetNames.Append(copy);
                }

                workbookPart.SaveRoot();
            });
        }

        /// <summary>Returns the source worksheet's print area and print titles.</summary>
        private static IReadOnlyList<OfficeXmlNode> GetSourcePrintDefinedNames(ExcelDocument sourceDocument, string sourceSheetName) {
            OfficeXmlNode sourceWorkbook = ExcelPartRef.Workbook(sourceDocument).Root;
            if (sourceWorkbook.IsNone) throw new InvalidOperationException("Workbook is null.");
            OfficeXmlNode sourceNames = sourceWorkbook.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames");
            if (sourceNames.IsNone || !sourceDocument.TryGetSheetPositionIndexByName(sourceSheetName, out ushort sourcePosition)) {
                return Array.Empty<OfficeXmlNode>();
            }

            return sourceNames.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName").ToList()
                .Where(name => name.UInt32Attribute("localSheetId") == sourcePosition
                    && CopiedPrintDefinedNames.Contains(name.Attribute("name"), StringComparer.OrdinalIgnoreCase)
                    && !string.IsNullOrWhiteSpace(name.InnerText))
                .ToList();
        }

        private sealed class WorksheetLayoutSnapshot {
            internal List<OfficeXmlNode> Elements { get; } = new List<OfficeXmlNode>();

            internal List<ExcelGridRow> Rows { get; } = new List<ExcelGridRow>();

            internal bool UsesStyles { get; private set; }

            internal void Add(OfficeXmlNode element) {
                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                Elements.Add(element);
                if (element.LocalName == "cols" && element.Children(ns, "col").ToList().Any(column => column.HasAttribute("style"))) {
                    UsesStyles = true;
                } else if (element.LocalName == "conditionalFormatting"
                    && element.Children(ns, "cfRule").ToList().Any(rule => rule.HasAttribute("dxfId"))) {
                    UsesStyles = true;
                }
            }

            internal void AddRow(uint? rowIndex, IEnumerable<OfficeXmlAttribute> attributes) {
                if (!rowIndex.HasValue) {
                    return;
                }

                ExcelGridRow? layoutRow = null;
                foreach (OfficeXmlAttribute attribute in attributes) {
                    if (!string.IsNullOrEmpty(attribute.NamespaceUri)
                        || Array.IndexOf(ValuesCopyRowLayoutAttributes, attribute.LocalName) < 0) {
                        continue;
                    }

                    layoutRow ??= new ExcelGridRow { RowIndex = rowIndex.Value };
                    layoutRow.Markup.SetAttribute(attribute.LocalName, attribute.Value);
                    if (attribute.LocalName == "s") {
                        UsesStyles = true;
                    }
                }

                if (layoutRow != null) {
                    Rows.Add(layoutRow);
                }
            }
        }
    }
}
