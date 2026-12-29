using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Indexes row layout, columns and merges from a stored worksheet without materializing its cells.</summary>
    internal static class ExcelWorksheetLayoutProjection {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const string Validation2010Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string FormulaNamespace = "http://schemas.microsoft.com/office/excel/2006/main";

        internal static OfficeXmlNode Read(byte[] bytes, int length, OfficeXmlNamespaces.Table namespaces) {
            var reader = new OfficeXmlPullReader(bytes, length, namespaces, processMarkupCompatibility: false);
            while (reader.Read() && reader.NodeKind != OfficeXmlNodeKind.StartElement) { }
            if (!reader.IsElement(Spreadsheet, "worksheet")) throw new OfficeInvalidFileException(OfficeLimitOwners.Excel, "The worksheet part has no worksheet element.");

            OfficeXmlTree tree = OfficeXmlTree.Create(namespaces, Spreadsheet, "worksheet");
            var root = new OfficeXmlNode(tree, tree.Root);
            int documentDepth = reader.Depth;
            if (reader.IsEmptyElement) return root;
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != documentDepth + 1) continue;

                if (reader.IsElement(Spreadsheet, "sheetFormatPr") && root.Child(Spreadsheet, "sheetFormatPr").IsNone) {
                    CopyAttributes(reader, root, "sheetFormatPr");
                } else if (reader.IsElement(Spreadsheet, "cols") && root.Child(Spreadsheet, "cols").IsNone) {
                    CopyCollection(reader, root, "cols", "col");
                    continue;
                } else if (reader.IsElement(Spreadsheet, "sheetData") && root.Child(Spreadsheet, "sheetData").IsNone) {
                    CopyCollection(reader, root, "sheetData", "row");
                    continue;
                } else if (reader.IsElement(Spreadsheet, "mergeCells") && root.Child(Spreadsheet, "mergeCells").IsNone) {
                    CopyCollection(reader, root, "mergeCells", "mergeCell");
                    continue;
                } else if (reader.IsElement(Spreadsheet, "autoFilter") && root.Child(Spreadsheet, "autoFilter").IsNone) {
                    CopyMetadataSubtree(reader, root, "autoFilter");
                    continue;
                } else if (reader.IsElement(Spreadsheet, "dataValidations") && root.Child(Spreadsheet, "dataValidations").IsNone) {
                    CopyMetadataSubtree(reader, root, "dataValidations");
                    continue;
                } else if (reader.IsElement(Spreadsheet, "extLst") && !reader.IsEmptyElement) {
                    CopyValidationExtensions(reader, root, namespaces);
                    continue;
                }
                if (!reader.IsEmptyElement) reader.SkipElement();
            }
            return root;
        }

        /// <summary>
        /// Copies the Office 2010 data validation records (rules that reference other worksheets) into an
        /// <c>extLst</c> of the same shape, so the projection lists every rule the worksheet holds.
        /// </summary>
        private static void CopyValidationExtensions(OfficeXmlPullReader reader, OfficeXmlNode root, OfficeXmlNamespaces.Table namespaces) {
            int validation2010 = namespaces.GetId(Validation2010Namespace);
            int formulas = namespaces.GetId(FormulaNamespace);
            OfficeXmlNode extensions = default;
            int depth = reader.Depth;
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) return;
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != depth + 1) continue;
                if (!reader.IsElement(Spreadsheet, "ext") || reader.IsEmptyElement
                    || !reader.TryGetAttribute(OfficeXmlNamespaces.None, "uri", out string uri)
                    || !string.Equals(uri, ExcelExtensionUris.DataValidation, StringComparison.OrdinalIgnoreCase)) {
                    if (!reader.IsEmptyElement) reader.SkipElement();
                    continue;
                }

                if (extensions.IsNone) extensions = root.Append(root.CreateElement(Spreadsheet, "extLst"));
                OfficeXmlNode extension = extensions.Append(extensions.CreateElement(Spreadsheet, "ext"));
                extension.SetAttribute("uri", uri);
                int extensionDepth = reader.Depth;
                while (reader.Read()) {
                    if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == extensionDepth) break;
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != extensionDepth + 1) continue;
                    if (reader.IsElement(validation2010, "dataValidations")) {
                        CopyExtendedSubtree(reader, extension, validation2010, formulas);
                    } else if (!reader.IsEmptyElement) {
                        reader.SkipElement();
                    }
                }
            }
        }

        private static void CopyExtendedSubtree(OfficeXmlPullReader reader, OfficeXmlNode parent, int validation2010, int formulas) {
            bool formulaElement = reader.NamespaceId == formulas;
            OfficeXmlNode node = parent.Append(formulaElement
                ? parent.CreateElement(FormulaNamespace, reader.LocalName, "xm")
                : parent.CreateElement(Validation2010Namespace, reader.LocalName, "x14"));
            for (int index = 0; index < reader.AttributeCount; index++) {
                if (reader.GetAttributeNamespace(index, out _) == OfficeXmlNamespaces.None) {
                    node.SetAttribute(reader.GetAttributeLocalName(index), reader.GetAttributeValue(index));
                }
            }
            if (reader.IsEmptyElement) return;

            int depth = reader.Depth;
            if (formulaElement) {
                var text = new OfficeCharBuffer();
                while (reader.Read()) {
                    if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) break;
                    if (reader.NodeKind == OfficeXmlNodeKind.Text) reader.AppendText(text);
                    else if (reader.NodeKind == OfficeXmlNodeKind.StartElement && !reader.IsEmptyElement) reader.SkipElement();
                }
                node.SetInnerText(text.ToString());
                return;
            }

            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) return;
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != depth + 1) continue;
                bool known = reader.IsElement(validation2010, "dataValidation") || reader.IsElement(validation2010, "formula1")
                    || reader.IsElement(validation2010, "formula2") || reader.IsElement(formulas, "f") || reader.IsElement(formulas, "sqref");
                if (known) CopyExtendedSubtree(reader, node, validation2010, formulas);
                else if (!reader.IsEmptyElement) reader.SkipElement();
            }
        }

        /// <summary>Reads the table name and its first filter without building the table columns or extensions.</summary>
        internal static OfficeXmlNode ReadTableFilter(byte[] bytes, int length, OfficeXmlNamespaces.Table namespaces) {
            var reader = new OfficeXmlPullReader(bytes, length, namespaces, processMarkupCompatibility: false);
            while (reader.Read() && reader.NodeKind != OfficeXmlNodeKind.StartElement) { }
            if (!reader.IsElement(Spreadsheet, "table")) return default;

            OfficeXmlTree tree = OfficeXmlTree.Create(namespaces, Spreadsheet, "table");
            var root = new OfficeXmlNode(tree, tree.Root);
            if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "name", out string name)) root.SetAttribute("name", name);
            if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "displayName", out string displayName)) root.SetAttribute("displayName", displayName);
            if (reader.IsEmptyElement) return root;

            int depth = reader.Depth;
            bool filterRead = false;
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != depth + 1) continue;
                if (!filterRead && reader.IsElement(Spreadsheet, "autoFilter")) {
                    filterRead = true;
                    CopyMetadataSubtree(reader, root, "autoFilter");
                } else if (!reader.IsEmptyElement) {
                    reader.SkipElement();
                }
            }
            return root;
        }

        private static void CopyCollection(OfficeXmlPullReader reader, OfficeXmlNode root, string collectionName, string childName) {
            OfficeXmlNode collection = CopyAttributes(reader, root, collectionName);
            if (reader.IsEmptyElement) return;

            int depth = reader.Depth;
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) return;
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != depth + 1) continue;
                if (reader.IsElement(Spreadsheet, childName)) CopyAttributes(reader, collection, childName);
                if (!reader.IsEmptyElement) reader.SkipElement();
            }
        }

        // The two metadata formats have at most four levels of recognized records. Unknown branches are skipped.
        private static void CopyMetadataSubtree(OfficeXmlPullReader reader, OfficeXmlNode parent, string name) {
            OfficeXmlNode node = CopyAttributes(reader, parent, name);
            if (reader.IsEmptyElement) return;

            int depth = reader.Depth;
            if (name is "formula1" or "formula2") {
                var text = new OfficeCharBuffer();
                while (reader.Read()) {
                    if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) break;
                    if (reader.NodeKind == OfficeXmlNodeKind.Text) reader.AppendText(text);
                    else if (reader.NodeKind == OfficeXmlNodeKind.StartElement && !reader.IsEmptyElement) reader.SkipElement();
                }
                node.SetInnerText(text.ToString());
                return;
            }

            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) return;
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != depth + 1) continue;
                if (reader.NamespaceId == Spreadsheet && IsMetadataChild(name, reader.LocalName)) {
                    CopyMetadataSubtree(reader, node, reader.LocalName);
                } else if (!reader.IsEmptyElement) {
                    reader.SkipElement();
                }
            }
        }

        private static bool IsMetadataChild(string parent, string child) => parent switch {
            "autoFilter" => child == "filterColumn",
            "filterColumn" => child is "filters" or "customFilters" or "top10" or "dynamicFilter" or "colorFilter" or "iconFilter",
            "filters" => child is "filter" or "dateGroupItem",
            "customFilters" => child == "customFilter",
            "dataValidations" => child == "dataValidation",
            "dataValidation" => child is "formula1" or "formula2",
            _ => false
        };

        private static OfficeXmlNode CopyAttributes(OfficeXmlPullReader reader, OfficeXmlNode parent, string name) {
            OfficeXmlNode child = parent.CreateElement(Spreadsheet, name);
            for (int index = 0; index < reader.AttributeCount; index++) {
                if (reader.GetAttributeNamespace(index, out _) == OfficeXmlNamespaces.None) {
                    child.SetAttribute(reader.GetAttributeLocalName(index), reader.GetAttributeValue(index));
                }
            }
            return parent.Append(child);
        }
    }
}
