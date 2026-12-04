using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Copies a worksheet that only refers to shared data inside the same workbook.</summary>
        private ExcelSheet? TryCopyOwnedWorksheet(ExcelSheet source, string name, ExcelSheetNameValidationMode validationMode) {
            return Locking.ExecuteWrite<ExcelSheet?>(EnsureLock(), () => {
                if (source.DeferredEntry is not { } entry || SourceFormat != ExcelFileFormat.Xlsx
                    || HasRecordedDeferredCellEdits()) return null;
                if (!TryReadOwnedPackage<(byte[]? Xml, string? Visibility, int SharedReferences)>((package, workbook) => {
                    if (!workbook.Sheets.Contains(entry)
                        || !package.PartExists(entry.PartName)
                        || package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(entry.PartName))) {
                        return default;
                    }

                    const int ns = OfficeXmlNamespaces.SpreadsheetML;
                    OfficeXmlNode root = ReadPartRoot(package, workbook.WorkbookPartName);
                    if (root.Child(ns, "definedNames").Child(ns, "definedName").Exists) return default;

                    OfficeXmlNode worksheet = ReadPartRoot(package, entry.PartName);
                    if (!CanCopyOwnedWorksheet(worksheet, out int sharedReferences)) return default;
                    if (sharedReferences > 0) {
                        string? strings = package.GetRelatedPartName(workbook.WorkbookPartName, SharedStringsRelationshipType);
                        if (strings == null || !package.PartExists(strings)) return default;
                    }

                    string? visibility = null;
                    foreach (OfficeXmlNode tab in root.Child(ns, "sheets").Children(ns, "sheet")) {
                        if (tab.Attribute(OfficeXmlNamespaces.Relationships, "id") != entry.RelationshipId) continue;
                        if (IsHiddenTab(tab)) visibility = tab.Attribute("state");
                        break;
                    }

                    return (Xml: (byte[]?)package.ReadPartBytes(entry.PartName), Visibility: visibility, SharedReferences: sharedReferences);
                }, out var copy) || copy.Xml == null) return null;

                EnsureSheetCacheInitialized(_lock);
                string validated = ValidateOrSanitizeSheetName(name, validationMode, currentSheetName: null);
                ExcelSheet copied = AddDeferredSheet(validated, copy.Xml, copy.Visibility, copy.SharedReferences);
                EnsureVisibleActiveWorksheetAfterCopy(copied);
                return copied;
            });
        }

        private static bool CanCopyOwnedWorksheet(OfficeXmlNode worksheet, out int sharedReferences) {
            sharedReferences = 0;
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            if (!worksheet.Is(ns, "worksheet")) return false;
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (child.NamespaceId != ns || child.LocalName is not ("sheetPr" or "dimension" or "sheetViews"
                    or "sheetFormatPr" or "cols" or "sheetData" or "sheetProtection" or "mergeCells" or "printOptions"
                    or "pageMargins" or "pageSetup" or "headerFooter" or "rowBreaks" or "colBreaks")) return false;
            }
            foreach (OfficeXmlNode data in worksheet.Children(ns, "sheetData")) {
                foreach (OfficeXmlNode row in data.Children(ns, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(ns, "c")) {
                        if (cell.Child(ns, "f").Exists || cell.Attribute("cm") != null || cell.Attribute("vm") != null) return false;
                        if (cell.Attribute("t") == "s") sharedReferences++;
                    }
                }
            }
            return true;
        }

        private static void AddCopiedSharedStringReferences(OfficeOpcEditablePackage package, string workbookPartName, int count) {
            string partName = package.GetRelatedPartName(workbookPartName, SharedStringsRelationshipType)
                ?? throw new InvalidDataException("A shared string table is missing.");
            using OfficePooledBytes bytes = package.ReadPart(partName, serializeParsedXml: true);
            var reader = new OfficeXmlPullReader(bytes.Array, bytes.Length, processMarkupCompatibility: false);
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                if (!reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "sst")
                    || !reader.TryGetAttribute(OfficeXmlNamespaces.None, "count", out string text)
                    || OfficeXmlViewValues.ParseUInt32(text) is not uint previous) return;

                uint total = checked(previous + (uint)count);
                if (reader.Transcoded) {
                    // The reader's byte offsets belong to its UTF-8 buffer. Serialize the updated XML before replacing the part.
                    OfficeXmlTree tree = OfficeXmlTree.Parse(bytes.Array, bytes.Length, package.Namespaces);
                    tree.SetAttribute(tree.Root, OfficeXmlNamespaces.None, "count", total.ToString(CultureInfo.InvariantCulture));
                    using var content = new MemoryStream();
                    var writer = new OfficeXmlUtf8Writer { Target = content };
                    tree.WriteTo(writer);
                    writer.Flush();
                    byte[] rewritten = content.ToArray();
                    package.ReplacePart(partName, rewritten, rewritten.Length);
                } else {
                    var edits = new ExcelPartEdits();
                    edits.SetAttribute(reader, "count", total.ToString(CultureInfo.InvariantCulture));
                    byte[] updated = edits.Apply(bytes.Array, bytes.Length, out int length);
                    package.ReplacePart(partName, updated, length);
                }
                return;
            }
        }
    }
}
