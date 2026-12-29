using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryWriteRichFormulaError(ExcelGridCell cell, string? error, DynamicArrayPlan? spillPlan = null) {
            if (error is not ("#CALC!" or "#SPILL!")) return false;
            ExcelPartRef metadataPart = _excelDocument.GetOrCreateCellMetadataPart();
            OfficeXmlNode metadata = metadataPart.Root;
            uint typeIndex = EnsureRichValueMetadataType(metadata);
            OfficeXmlNode future = EnsureFutureMetadata(metadata, RichValueMetadataName);
            OfficeXmlNode blocks = GetOrCreateMetadataChild(metadata, "valueMetadata");
            ExcelPartRef valuePart = _excelDocument.GetOrCreateRichValuePart();
            ExcelPartRef structurePart = _excelDocument.GetOrCreateRichValueStructurePart();

            bool emptyArray = error == "#CALC!" && cell.CellFormula?.FormulaType == ExcelFormulaKind.Array;
            string errorType = error == "#CALC!" ? "13" : "8";
            (string Name, string Type, string Value)[] fields = spillPlan != null && error == "#SPILL!"
                ? new[] { ("colOffset", "i", spillPlan.ErrorColumns.ToString(CultureInfo.InvariantCulture)),
                    ("errorType", "i", errorType), ("rwOffset", "i", spillPlan.ErrorRows.ToString(CultureInfo.InvariantCulture)),
                    ("subType", "i", spillPlan.ErrorSubtype.ToString(CultureInfo.InvariantCulture)) }
                : new[] { ("errorType", "i", errorType), emptyArray ? ("subType", "i", "3") : ("propagated", "b", "1") };
            uint metadataIndex = AddRichFormulaError(future, blocks, valuePart.Root, structurePart.Root, typeIndex, fields, out bool changed);
            if (changed) {
                valuePart.SaveRoot();
                structurePart.SaveRoot();
                metadataPart.SaveRoot();
            }

            cell.ValueType = ExcelCellValueType.Error;
            cell.ValueText = "#VALUE!";
            cell.ValueMetadataIndex = metadataIndex;
            cell.InlineString = default;
            return true;
        }

        /// <summary>Adds the errors of an imported workbook, so that the first one gets value-metadata index 1.</summary>
        internal static void AddImportedErrors(OfficeXmlNode metadata, OfficeXmlNode values, OfficeXmlNode structures, IReadOnlyList<RichValueError> errors) {
            uint typeIndex = EnsureRichValueMetadataType(metadata);
            OfficeXmlNode future = EnsureFutureMetadata(metadata, RichValueMetadataName);
            OfficeXmlNode blocks = GetOrCreateMetadataChild(metadata, "valueMetadata");
            foreach (RichValueError error in errors) AddRichFormulaError(future, blocks, values, structures, typeIndex, error.Fields, out _);
        }

        private static uint AddRichFormulaError(OfficeXmlNode future, OfficeXmlNode blocks, OfficeXmlNode values, OfficeXmlNode structures,
            uint typeIndex, IReadOnlyList<(string Name, string Type, string Value)> fields, out bool changed) {
            const string rich = RichValueErrorLookup.RichData;
            int valueIndex = AddRichValue(values, structures, fields, out changed);
            var existingFuture = future.Children(WorksheetMarkup, "bk").ToList();
            int futureIndex = existingFuture.FindIndex(item => RichValueErrorLookup.FindValueBlock(item).UInt32Attribute("i") == (uint)valueIndex);
            if (futureIndex < 0) {
                changed = true;
                futureIndex = existingFuture.Count;
                OfficeXmlNode block = future.Append(future.CreateElement(WorksheetMarkup, "bk"));
                OfficeXmlNode extensions = block.Append(block.CreateElement(WorksheetMarkup, "extLst"));
                OfficeXmlNode extension = extensions.Append(extensions.CreateElement(WorksheetMarkup, "ext"));
                extension.SetAttribute("uri", RichValueMetadataExtensionUri);
                extension.Append(extension.CreateElement(rich, "rvb", "xlrd")).SetUInt32Attribute("i", (uint)valueIndex);
            }

            var existingBlocks = blocks.Children(WorksheetMarkup, "bk").ToList();
            int blockIndex = existingBlocks.FindIndex(item => {
                OfficeXmlNode record = item.Child(WorksheetMarkup, "rc");
                return item.Children(WorksheetMarkup, "rc").Count == 1 && record.UInt32Attribute("t") == typeIndex
                    && record.UInt32Attribute("v") == (uint)futureIndex;
            });
            if (blockIndex < 0) {
                changed = true;
                blockIndex = existingBlocks.Count;
                OfficeXmlNode block = blocks.Append(blocks.CreateElement(WorksheetMarkup, "bk"));
                OfficeXmlNode record = block.Append(block.CreateElement(WorksheetMarkup, "rc"));
                record.SetUInt32Attribute("t", typeIndex);
                record.SetUInt32Attribute("v", (uint)futureIndex);
            }
            future.SetUInt32Attribute("count", (uint)future.Children(WorksheetMarkup, "bk").Count);
            blocks.SetUInt32Attribute("count", (uint)blocks.Children(WorksheetMarkup, "bk").Count);
            return (uint)blockIndex + 1U;
        }

        /// <summary>The zero-based index of the rich value with these fields, which is added when there is none.</summary>
        internal static int AddRichValue(OfficeXmlNode values, OfficeXmlNode structures, IReadOnlyList<(string Name, string Type, string Value)> fields, out bool changed) {
            const string rich = RichValueErrorLookup.RichData;
            var existingStructures = RichElements(structures, "s");
            int structureIndex = existingStructures.FindIndex(item => item.Attribute("t") == "_error"
                && RichElements(item, "k").Select(key => (key.Attribute("n"), key.Attribute("t")))
                    .SequenceEqual(fields.Select(field => ((string?)field.Name, (string?)field.Type))));
            changed = structureIndex < 0;
            if (structureIndex < 0) {
                structureIndex = existingStructures.Count;
                OfficeXmlNode structure = structures.Append(structures.CreateElement(rich, "s", "xlrd"));
                structure.SetAttribute("t", "_error");
                foreach (var field in fields) {
                    OfficeXmlNode key = structure.Append(structure.CreateElement(rich, "k", "xlrd"));
                    key.SetAttribute("n", field.Name);
                    key.SetAttribute("t", field.Type);
                }
            }

            var existingValues = RichElements(values, "rv");
            int valueIndex = existingValues.FindIndex(item => item.UInt32Attribute("s") == (uint)structureIndex
                && RichElements(item, "v").Select(value => value.InnerText).SequenceEqual(fields.Select(field => field.Value)));
            if (valueIndex < 0) {
                changed = true;
                valueIndex = existingValues.Count;
                OfficeXmlNode value = values.Append(values.CreateElement(rich, "rv", "xlrd"));
                value.SetUInt32Attribute("s", (uint)structureIndex);
                foreach (var field in fields) {
                    value.Append(value.CreateElement(rich, "v", "xlrd")).SetInnerText(field.Value);
                }
            }
            values.SetUInt32Attribute("count", (uint)RichElements(values, "rv").Count);
            structures.SetUInt32Attribute("count", (uint)RichElements(structures, "s").Count);
            return valueIndex;
        }

        private static List<OfficeXmlNode> RichElements(OfficeXmlNode root, string name) {
            var elements = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode element in root.Children()) {
                if (element.Is(RichValueErrorLookup.RichData, name)) elements.Add(element);
            }
            return elements;
        }
    }
}
