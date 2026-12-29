using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const string TableSlicerCachesExtensionUri = "{46BE6895-7355-4a93-B00E-2C351335B9C9}";
        private const string TableSlicerListExtensionUri = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}";
        private const string TableSlicerCacheExtensionUri = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}";

        /// <summary>The table and column a table slicer filters.</summary>
        private readonly struct SlicerTableSource {
            internal SlicerTableSource(string name, uint tableId, OfficeXmlNode table) {
                Name = name;
                TableId = tableId;
                Table = table;
            }

            internal string Name { get; }
            internal uint TableId { get; }
            internal OfficeXmlNode Table { get; }
        }

        private bool TryFindSlicerTable(string source, out SlicerTableSource table) {
            string name = source.Trim();
            foreach (ExcelPartRef worksheetPart in ExcelPartRef.WorksheetParts(this)) {
                foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode root = tablePart.Root;
                    if (root.IsNone) continue;
                    if (!string.Equals(root.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)
                        && !string.Equals(root.Attribute("displayName"), name, StringComparison.OrdinalIgnoreCase)) continue;
                    uint tableId = root.UInt32Attribute("id")
                        ?? throw new InvalidDataException($"Table '{name}' has no id, so a slicer cannot refer to it.");
                    table = new SlicerTableSource(root.Attribute("displayName") ?? root.Attribute("name") ?? name, tableId, root);
                    return true;
                }
            }
            table = default;
            return false;
        }

        private ExcelPivotInteractionInfo AddTableSlicer(SlicerTableSource table, string column, string worksheetName,
            ExcelSlicerViewOptions options) {
            uint columnId = ResolveTableSlicerColumn(table, column, out string columnName);
            ExcelSheet targetSheet = ResolvePivotInteractionWorksheet(worksheetName);
            ValidatePivotInteractionPlacement(options.Row, options.Column, options.Width, options.Height);
            if (options.ItemColumns < 1 || options.ItemColumns > 20000) {
                throw new ArgumentOutOfRangeException(nameof(options), "Slicer item columns must be between 1 and 20,000.");
            }

            ExcelPivotInteractionInfo? created = null;
            targetSheet.ApplyTransactionalMutation(_ => {
                string viewName = ResolveNativeInteractionName(options.Name, "Slicer_" + columnName, EnumeratePivotInteractionNames());
                ExcelPartRef cachePart = ResolveOrCreateTableSlicerCache(table, columnId, columnName, options.CacheName);
                string cacheName = cachePart.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.Name
                    ?? throw new InvalidDataException("Native slicer cache has no name.");

                ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(targetSheet);
                ExcelPartRef slicersPart = FindSlicerViewPart(worksheetPart, tableSlicers: true);
                if (slicersPart.IsNone) slicersPart = worksheetPart.AddNewPart(ExcelPartKind.Slicers);
                var views = slicersPart.ReadPivotXml<PivotXml.Slicers>() ?? new PivotXml.Slicers();
                views.Append(new PivotXml.Slicer {
                    Name = viewName,
                    Cache = cacheName,
                    Caption = string.IsNullOrWhiteSpace(options.Caption) ? Utilities.ExcelSanitizer.EncodeTableColumnName(columnName) : options.Caption!.Trim(),
                    ColumnCount = (uint)options.ItemColumns,
                    ShowCaption = options.ShowCaption,
                    LockedPosition = options.LockedPosition,
                    RowHeight = 19U * 12700U,
                    Style = ValidateBuiltInInteractionStyle(options.Style, "SlicerStyle", 6)
                });
                slicersPart.WritePivotXml(views);
                EnsureWorksheetPartReference(worksheetPart, slicersPart, TableSlicerListExtensionUri, Excel2010PivotInteractionNamespace,
                    "slicerList", "slicer", "x14");
                targetSheet.AddPivotInteractionDrawing(viewName, options.Row, options.Column, options.Width, options.Height, timeline: false, tableSlicer: true);
                ExcelPartRef.SaveWorksheetElement(targetSheet);
                MarkMetadataPartChanged();
                created = new ExcelPivotInteractionInfo(
                    ExcelPivotInteractionCacheKind.Slicer,
                    viewName,
                    cacheName,
                    columnName,
                    null,
                    targetSheet.Name,
                    RequireRelationshipId(worksheetPart, slicersPart),
                    table.Name);
                return 1;
            }, new ExcelMutationPlanOptions(), CancellationToken.None);
            return created!;
        }

        private static uint ResolveTableSlicerColumn(SlicerTableSource table, string column, out string columnName) {
            OfficeXmlNode columns = table.Table.Child(OfficeXmlNamespaces.SpreadsheetML, "tableColumns");
            foreach (OfficeXmlNode tableColumn in columns.Children(OfficeXmlNamespaces.SpreadsheetML, "tableColumn")) {
                if (!string.Equals(Utilities.ExcelSanitizer.DecodeXString(tableColumn.Attribute("name") ?? string.Empty), column, StringComparison.OrdinalIgnoreCase)) continue;
                columnName = Utilities.ExcelSanitizer.DecodeXString(tableColumn.Attribute("name") ?? string.Empty);
                return tableColumn.UInt32Attribute("id")
                    ?? throw new InvalidDataException($"Column '{columnName}' of table '{table.Name}' has no id.");
            }
            throw new ArgumentException($"Table '{table.Name}' has no column '{column}'.", nameof(column));
        }

        /// <summary>
        /// A table slicer cache holds no item list: Excel reads the items from the table. The binding sits in the
        /// Office 2013 <c>tableSlicerCache</c> extension, and the workbook lists the cache in its own extension.
        /// </summary>
        private ExcelPartRef ResolveOrCreateTableSlicerCache(SlicerTableSource table, uint columnId, string columnName,
            string? requestedCacheName) {
            ExcelPartRef existing = ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.SlicerCache).FirstOrDefault(part => {
                PivotXml.SlicerCacheDefinition? definition = part.ReadPivotXml<PivotXml.SlicerCacheDefinition>();
                if (ReadTableSlicerBinding(definition) is not { } binding
                    || binding.TableId != table.TableId
                    || binding.ColumnId != columnId) return false;
                return string.IsNullOrWhiteSpace(requestedCacheName)
                    || string.Equals(definition!.Name, requestedCacheName!.Trim(), StringComparison.OrdinalIgnoreCase);
            });
            if (existing.Exists) return existing;
            if (!string.IsNullOrWhiteSpace(requestedCacheName)) {
                throw new InvalidOperationException($"Native slicer cache '{requestedCacheName}' was not found for column '{columnName}' of table '{table.Name}'.");
            }

            OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
            string name = ResolveNativeInteractionName(null, "SlicerCache_" + ToDefinedNameText(columnName), ExcelPartRef.Workbook(this)
                .PartsOfKind(ExcelPartKind.SlicerCache)
                .Select(part => part.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.Name ?? string.Empty)
                .Concat(workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames")
                    .Children(OfficeXmlNamespaces.SpreadsheetML, "definedName").ToList()
                    .Select(definedName => definedName.Attribute("name") ?? string.Empty)));
            var definition = new PivotXml.SlicerCacheDefinition {
                Name = name,
                SourceName = Utilities.ExcelSanitizer.EncodeTableColumnName(columnName)
            };
            XNamespace x14 = PivotXml.Element.Excel2010;
            XNamespace x15 = PivotXml.Element.Excel2013;
            definition.Node.Add(new XElement(x14 + "extLst",
                new XElement(PivotXml.Element.Main + "ext",
                    new XAttribute(XNamespace.Xmlns + "x15", x15.NamespaceName),
                    new XAttribute("uri", TableSlicerCacheExtensionUri),
                    new XElement(x15 + "tableSlicerCache",
                        new XAttribute("tableId", table.TableId),
                        new XAttribute("column", columnId)))));
            ExcelPartRef part = ExcelPartRef.Workbook(this).AddNewPart(ExcelPartKind.SlicerCache);
            part.WritePivotXml(definition);
            // Excel gives every slicer cache a workbook name that evaluates to #N/A.
            AppendDefinedName(GetOrCreateDefinedNameList(workbook), name, SlicerCacheNameExpression, sheetIndex: null);
            InvalidateDefinedNameInputs();
            EnsureWorkbookPartReference(part, TableSlicerCachesExtensionUri, Excel2013PivotInteractionNamespace,
                "slicerCaches", "slicerCache", "x15", Excel2010PivotInteractionNamespace, "x14");
            return part;
        }

        private const string SlicerCacheNameExpression = "#N/A";

        /// <summary>Column text made usable in a workbook name: characters a name cannot hold become underscores.</summary>
        private static string ToDefinedNameText(string text) {
            var builder = new System.Text.StringBuilder(text.Length);
            foreach (char character in text) builder.Append(char.IsLetterOrDigit(character) || character == '_' || character == '.' ? character : '_');
            return builder.ToString();
        }

        /// <summary>Removes the workbook name Excel keeps for a slicer or timeline cache.</summary>
        private void RemoveSlicerCacheName(OfficeXmlNode workbook, string cacheName) {
            OfficeXmlNode names = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames");
            bool removed = false;
            foreach (OfficeXmlNode definedName in names.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName").ToList()) {
                if (!string.Equals(definedName.Attribute("name"), cacheName, StringComparison.OrdinalIgnoreCase)
                    || definedName.Attribute("localSheetId") != null
                    || !string.Equals(definedName.InnerText.Trim(), SlicerCacheNameExpression, StringComparison.Ordinal)) continue;
                definedName.Remove();
                removed = true;
            }
            if (!removed) return;
            if (names.FirstChild.IsNone) names.Remove();
            InvalidateDefinedNameInputs();
        }

        /// <summary>The name of a slicer cache bound to one of the given columns of a table, or null when none is.</summary>
        internal string? FindTableSlicerCacheName(uint tableId, IReadOnlyCollection<uint> columnIds) {
            foreach (ExcelPartRef part in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.SlicerCache)) {
                PivotXml.SlicerCacheDefinition? definition = part.ReadPivotXml<PivotXml.SlicerCacheDefinition>();
                if (ReadTableSlicerBinding(definition) is { } binding && binding.TableId == tableId && columnIds.Contains(binding.ColumnId)) {
                    return definition!.Name ?? string.Empty;
                }
            }
            return null;
        }

        /// <summary>The table id and table column id a slicer cache is bound to, or null for a PivotTable cache.</summary>
        private static (uint TableId, uint ColumnId)? ReadTableSlicerBinding(PivotXml.SlicerCacheDefinition? definition) {
            if (definition == null) return null;
            foreach (XElement extensionList in definition.Node.Elements()) {
                if (extensionList.Name.LocalName != "extLst") continue;
                foreach (XElement extension in extensionList.Elements()) {
                    if (!string.Equals((string?)extension.Attribute("uri"), TableSlicerCacheExtensionUri, StringComparison.OrdinalIgnoreCase)) continue;
                    XElement? binding = extension.Element(PivotXml.Element.Excel2013 + "tableSlicerCache");
                    if (binding != null
                        && uint.TryParse((string?)binding.Attribute("tableId"), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out uint tableId)
                        && uint.TryParse((string?)binding.Attribute("column"), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out uint columnId)) {
                        return (tableId, columnId);
                    }
                }
            }
            return null;
        }

        private Dictionary<uint, string> ReadTableNamesById() {
            var names = new Dictionary<uint, string>();
            foreach (ExcelPartRef worksheetPart in ExcelPartRef.WorksheetParts(this)) {
                foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode root = tablePart.Root;
                    if (root.UInt32Attribute("id") is uint id) {
                        names[id] = root.Attribute("displayName") ?? root.Attribute("name") ?? string.Empty;
                    }
                }
            }
            return names;
        }

        /// <summary>
        /// The slicers part listed in the worksheet's PivotTable slicer list or, for table slicers, in the slicer list
        /// of the Office 2013 extension. Excel keeps the two kinds of view in separate parts.
        /// </summary>
        private static ExcelPartRef FindSlicerViewPart(ExcelPartRef worksheetPart, bool tableSlicers) {
            OfficeXmlNode extensionList = worksheetPart.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "extLst");
            if (extensionList.IsNone) return default;
            OfficeXmlNode extension = FindPivotInteractionExtension(extensionList,
                tableSlicers ? TableSlicerListExtensionUri : SlicerListExtensionUri);
            OfficeXmlNode list = extension.IsNone ? default : extension.Child(Excel2010PivotInteractionNamespace, "slicerList");
            if (list.IsNone) return default;
            for (OfficeXmlNode reference = list.FirstChild; !reference.IsNone; reference = reference.NextSibling) {
                if (!reference.Is(Excel2010PivotInteractionNamespace, "slicer")) continue;
                string? id = reference.Attribute(OfficeXmlNamespaces.Relationships, "id");
                ExcelPartRef part = worksheetPart.PartsOfKind(ExcelPartKind.Slicers)
                    .FirstOrDefault(candidate => string.Equals(worksheetPart.GetIdOfPart(candidate), id, StringComparison.Ordinal));
                if (part.Exists) return part;
            }
            return default;
        }
    }
}
