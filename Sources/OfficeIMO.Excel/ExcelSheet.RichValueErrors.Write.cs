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
            IReadOnlyList<uint> added = AppendRichValues(values, structures, errors);
            foreach (uint value in added) {
                AppendValueBlock(future, value);
                AppendMetadataBlock(blocks, typeIndex, value);
            }
            future.SetUInt32Attribute("count", (uint)added.Count);
            blocks.SetUInt32Attribute("count", (uint)added.Count);
        }

        /// <summary>Adds a rich value for each error without looking for one that is there already, and returns their zero-based indexes.</summary>
        internal static IReadOnlyList<uint> AppendRichValues(OfficeXmlNode values, OfficeXmlNode structures, IReadOnlyList<RichValueError> errors) {
            static string Layout(IEnumerable<(string? Name, string? Type)> keys) => string.Join("\u0001", keys.Select(static key => key.Name + "\u0002" + key.Type));
            var layouts = new Dictionary<string, uint>(StringComparer.Ordinal);
            List<OfficeXmlNode> existing = RichElements(structures, "s");
            for (int index = 0; index < existing.Count; index++) {
                if (existing[index].Attribute("t") != "_error") continue;
                string layout = Layout(RichElements(existing[index], "k").Select(static key => (key.Attribute("n"), key.Attribute("t"))));
                if (!layouts.ContainsKey(layout)) layouts.Add(layout, (uint)index);
            }
            uint structureCount = (uint)existing.Count, valueCount = (uint)RichElements(values, "rv").Count;
            var added = new List<uint>(errors.Count);
            foreach (RichValueError error in errors) {
                string layout = Layout(error.Fields.Select(static field => ((string?)field.Name, (string?)field.Type)));
                if (!layouts.TryGetValue(layout, out uint structure)) {
                    layouts.Add(layout, structure = structureCount++);
                    AppendRichStructure(structures, error.Fields);
                }
                AppendRichValue(values, structure, error.Fields);
                added.Add(valueCount++);
            }
            values.SetUInt32Attribute("count", valueCount);
            structures.SetUInt32Attribute("count", structureCount);
            return added;
        }

        private static void AppendRichStructure(OfficeXmlNode structures, IReadOnlyList<(string Name, string Type, string Value)> fields) {
            OfficeXmlNode structure = structures.Append(structures.CreateElement(RichValueErrorLookup.RichData, "s", "xlrd"));
            structure.SetAttribute("t", "_error");
            foreach (var field in fields) {
                OfficeXmlNode key = structure.Append(structure.CreateElement(RichValueErrorLookup.RichData, "k", "xlrd"));
                key.SetAttribute("n", field.Name);
                key.SetAttribute("t", field.Type);
            }
        }

        private static void AppendRichValue(OfficeXmlNode values, uint structure, IReadOnlyList<(string Name, string Type, string Value)> fields) {
            OfficeXmlNode value = values.Append(values.CreateElement(RichValueErrorLookup.RichData, "rv", "xlrd"));
            value.SetUInt32Attribute("s", structure);
            foreach (var field in fields) value.Append(value.CreateElement(RichValueErrorLookup.RichData, "v", "xlrd")).SetInnerText(field.Value);
        }

        private static void AppendValueBlock(OfficeXmlNode future, uint value) {
            OfficeXmlNode block = future.Append(future.CreateElement(WorksheetMarkup, "bk"));
            OfficeXmlNode extensions = block.Append(block.CreateElement(WorksheetMarkup, "extLst"));
            OfficeXmlNode extension = extensions.Append(extensions.CreateElement(WorksheetMarkup, "ext"));
            extension.SetAttribute("uri", RichValueMetadataExtensionUri);
            extension.Append(extension.CreateElement(RichValueErrorLookup.RichData, "rvb", "xlrd")).SetUInt32Attribute("i", value);
        }

        private static void AppendMetadataBlock(OfficeXmlNode blocks, uint type, uint value) {
            OfficeXmlNode block = blocks.Append(blocks.CreateElement(WorksheetMarkup, "bk"));
            OfficeXmlNode record = block.Append(block.CreateElement(WorksheetMarkup, "rc"));
            record.SetUInt32Attribute("t", type);
            record.SetUInt32Attribute("v", value);
        }

        private static uint AddRichFormulaError(OfficeXmlNode future, OfficeXmlNode blocks, OfficeXmlNode values, OfficeXmlNode structures,
            uint typeIndex, IReadOnlyList<(string Name, string Type, string Value)> fields, out bool changed) {
            int valueIndex = AddRichValue(values, structures, fields, out changed);
            var existingFuture = future.Children(WorksheetMarkup, "bk").ToList();
            int futureIndex = existingFuture.FindIndex(item => RichValueErrorLookup.FindValueBlock(item).UInt32Attribute("i") == (uint)valueIndex);
            if (futureIndex < 0) {
                changed = true;
                futureIndex = existingFuture.Count;
                AppendValueBlock(future, (uint)valueIndex);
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
                AppendMetadataBlock(blocks, typeIndex, (uint)futureIndex);
            }
            future.SetUInt32Attribute("count", (uint)future.Children(WorksheetMarkup, "bk").Count);
            blocks.SetUInt32Attribute("count", (uint)blocks.Children(WorksheetMarkup, "bk").Count);
            return (uint)blockIndex + 1U;
        }

        /// <summary>The zero-based index of the rich value with these fields, which is added when there is none.</summary>
        private static int AddRichValue(OfficeXmlNode values, OfficeXmlNode structures, IReadOnlyList<(string Name, string Type, string Value)> fields, out bool changed) {
            var existingStructures = RichElements(structures, "s");
            int structureIndex = existingStructures.FindIndex(item => item.Attribute("t") == "_error"
                && RichElements(item, "k").Select(key => (key.Attribute("n"), key.Attribute("t")))
                    .SequenceEqual(fields.Select(field => ((string?)field.Name, (string?)field.Type))));
            changed = structureIndex < 0;
            if (structureIndex < 0) {
                structureIndex = existingStructures.Count;
                AppendRichStructure(structures, fields);
            }

            var existingValues = RichElements(values, "rv");
            int valueIndex = existingValues.FindIndex(item => item.UInt32Attribute("s") == (uint)structureIndex
                && RichElements(item, "v").Select(value => value.InnerText).SequenceEqual(fields.Select(field => field.Value)));
            if (valueIndex < 0) {
                changed = true;
                valueIndex = existingValues.Count;
                AppendRichValue(values, (uint)structureIndex, fields);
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
