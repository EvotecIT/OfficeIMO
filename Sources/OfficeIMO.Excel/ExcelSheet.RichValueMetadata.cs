using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal const string RichValueMetadataName = "XLRICHVALUE";
        private const string RichValueMetadataExtensionUri = "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}";
        private const string DynamicArrayMetadataName = "XLDAPR";
        private const string DynamicArrayMetadataExtensionUri = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";
        private const string DynamicArrayMetadataNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
        private static readonly string[] CommonMetadataFlags = {
            "copy", "pasteAll", "pasteValues", "merge", "splitFirst", "rowColShift", "clearFormats",
            "clearComments", "assign", "coerce"
        };

        private uint EnsureDynamicArrayMetadata() {
            ExcelPartRef part = _excelDocument.GetOrCreateCellMetadataPart();
            uint index = EnsureDynamicArrayMetadata(part.Root);
            part.SaveRoot();
            return index;
        }

        /// <summary>
        /// A cell metadata part whose first cell block marks a dynamic array when the workbook has one, and whose value blocks
        /// name <paramref name="carried"/>, or else <paramref name="errors"/> with the parts for their rich values, in order.
        /// </summary>
        internal static byte[] CreateCellMetadata(bool dynamicArray, IReadOnlyList<RichValueError> errors, IReadOnlyList<uint>? carried, out byte[]? richValues, out byte[]? richStructures) {
            var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), OfficeXmlNamespaces.SpreadsheetML, "metadata", 32);
            var root = new OfficeXmlNode(tree, tree.Root);
            if (dynamicArray) EnsureDynamicArrayMetadata(root);
            richValues = richStructures = null;
            if (carried?.Count > 0) {
                AddImportedValueBlocks(root, carried);
            } else if (errors.Count != 0) {
                OfficeXmlNode values = CreateRichRoot("rvData"), structures = CreateRichRoot("rvStructures");
                AddImportedErrors(root, values, structures, errors);
                richValues = values.OuterXmlPreservingMarkup();
                richStructures = structures.OuterXmlPreservingMarkup();
            }
            return root.OuterXmlPreservingMarkup();
        }

        /// <summary>An empty root for a rich value or rich value structure part.</summary>
        internal static OfficeXmlNode CreateRichRoot(string name) {
            var namespaces = new OfficeXmlNamespaces.Table();
            OfficeXmlTree tree = OfficeXmlTree.Create(namespaces, namespaces.GetId(RichValueErrorLookup.RichData), name, 8);
            var root = new OfficeXmlNode(tree, tree.Root);
            root.DeclareNamespace("xlrd", RichValueErrorLookup.RichData);
            return root;
        }

        private static uint EnsureDynamicArrayMetadata(OfficeXmlNode metadata) {
            uint type = EnsureMetadataType(metadata, DynamicArrayMetadataName, forCell: true);
            OfficeXmlNode future = EnsureFutureMetadata(metadata, DynamicArrayMetadataName);
            List<OfficeXmlNode> futureBlocks = future.Children(WorksheetMarkup, "bk").ToList();
            int futureIndex = futureBlocks.FindIndex(HasDynamicArrayProperties);
            if (futureIndex < 0) {
                futureIndex = futureBlocks.Count;
                OfficeXmlNode extension = AppendMetadataFutureExtension(future, DynamicArrayMetadataExtensionUri);
                var properties = extension.Append(extension.CreateElement(DynamicArrayMetadataNamespace, "dynamicArrayProperties", "xda"));
                properties.SetBooleanAttribute("fDynamic", true);
                properties.SetBooleanAttribute("fCollapsed", false);
                future.SetUInt32Attribute("count", (uint)futureIndex + 1);
            }

            OfficeXmlNode cells = GetOrCreateMetadataChild(metadata, "cellMetadata");
            List<OfficeXmlNode> blocks = cells.Children(WorksheetMarkup, "bk").ToList();
            int blockIndex = blocks.FindIndex(block => {
                OfficeXmlNode record = block.Child(WorksheetMarkup, "rc");
                return block.Children(WorksheetMarkup, "rc").Count == 1
                    && record.UInt32Attribute("t") == type && record.UInt32Attribute("v") == (uint)futureIndex;
            });
            if (blockIndex < 0) {
                blockIndex = blocks.Count;
                OfficeXmlNode block = cells.Append(cells.CreateElement(WorksheetMarkup, "bk"));
                OfficeXmlNode record = block.Append(block.CreateElement(WorksheetMarkup, "rc"));
                record.SetUInt32Attribute("t", type);
                record.SetUInt32Attribute("v", (uint)futureIndex);
                cells.SetUInt32Attribute("count", (uint)blockIndex + 1);
            }
            return (uint)blockIndex + 1;
        }

        private static bool HasDynamicArrayProperties(OfficeXmlNode block) {
            foreach (OfficeXmlNode list in block.Children(WorksheetMarkup, "extLst")) {
                foreach (OfficeXmlNode extension in list.Children(WorksheetMarkup, "ext")) {
                    OfficeXmlNode properties = extension.Child(DynamicArrayMetadataNamespace, "dynamicArrayProperties");
                    if (properties.BooleanAttribute("fDynamic") == true && properties.BooleanAttribute("fCollapsed") != true) return true;
                }
            }
            return false;
        }

        private static OfficeXmlNode AppendMetadataFutureExtension(OfficeXmlNode future, string uri) {
            OfficeXmlNode block = future.Append(future.CreateElement(WorksheetMarkup, "bk"));
            OfficeXmlNode extensions = block.Append(block.CreateElement(WorksheetMarkup, "extLst"));
            OfficeXmlNode extension = extensions.Append(extensions.CreateElement(WorksheetMarkup, "ext"));
            extension.SetAttribute("uri", uri);
            return extension;
        }

        internal static uint EnsureRichValueMetadataType(OfficeXmlNode metadata) =>
            EnsureMetadataType(metadata, RichValueMetadataName, forCell: false);

        private static uint EnsureMetadataType(OfficeXmlNode metadata, string name, bool forCell) {
            OfficeXmlNode types = metadata.Child(WorksheetMarkup, "metadataTypes");
            if (types.IsNone) types = metadata.InsertBefore(metadata.CreateElement(WorksheetMarkup, "metadataTypes"), metadata.FirstChild);
            List<OfficeXmlNode> existing = types.Children(WorksheetMarkup, "metadataType").ToList();
            int index = existing.FindIndex(type => string.Equals(type.Attribute("name"), name,
                forCell ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase));
            if (index >= 0) {
                if (!forCell) types.SetUInt32Attribute("count", (uint)existing.Count);
                return (uint)index + 1;
            }

            OfficeXmlNode added = types.Append(types.CreateElement(WorksheetMarkup, "metadataType"));
            added.SetAttribute("name", name);
            added.SetUInt32Attribute("minSupportedVersion", 120000U);
            foreach (string flag in CommonMetadataFlags) added.SetBooleanAttribute(flag, true);
            if (forCell) added.SetBooleanAttribute("cellMeta", true);
            uint count = (uint)existing.Count + 1;
            types.SetUInt32Attribute("count", count);
            return count;
        }

        internal static OfficeXmlNode EnsureFutureMetadata(OfficeXmlNode metadata, string name) {
            foreach (OfficeXmlNode future in metadata.Children(WorksheetMarkup, "futureMetadata")) {
                if (string.Equals(future.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)) return future;
            }

            OfficeXmlNode before = default;
            foreach (OfficeXmlNode child in metadata.Children()) {
                if (child.Is(WorksheetMarkup, "cellMetadata") || child.Is(WorksheetMarkup, "valueMetadata")) {
                    before = child;
                    break;
                }
            }
            OfficeXmlNode added = metadata.InsertBefore(metadata.CreateElement(WorksheetMarkup, "futureMetadata"), before);
            added.SetAttribute("name", name);
            added.SetUInt32Attribute("count", 0U);
            return added;
        }

        internal static OfficeXmlNode GetOrCreateMetadataChild(OfficeXmlNode metadata, string name) {
            OfficeXmlNode child = metadata.Child(WorksheetMarkup, name);
            return child.Exists ? child : metadata.Append(metadata.CreateElement(WorksheetMarkup, name));
        }
    }
}
