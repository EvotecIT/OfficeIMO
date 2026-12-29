using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryWriteRichFormulaError(ExcelGridCell cell, string? error, DynamicArrayPlan? spillPlan = null) {
            if (error is not ("#CALC!" or "#SPILL!")) return false;
            bool emptyArray = error == "#CALC!" && cell.CellFormula?.FormulaType == ExcelFormulaKind.Array;
            string errorType = error == "#CALC!" ? "13" : "8";
            (string Name, string Type, string Value)[] fields = spillPlan != null && error == "#SPILL!"
                ? new[] { ("colOffset", "i", spillPlan.ErrorColumns.ToString(CultureInfo.InvariantCulture)),
                    ("errorType", "i", errorType), ("rwOffset", "i", spillPlan.ErrorRows.ToString(CultureInfo.InvariantCulture)),
                    ("subType", "i", spillPlan.ErrorSubtype.ToString(CultureInfo.InvariantCulture)) }
                : new[] { ("errorType", "i", errorType), emptyArray ? ("subType", "i", "3") : ("propagated", "b", "1") };
            uint metadataIndex = _excelDocument.GetOrAddRichValueError(new RichValueError(fields,
                RichValueError.CreateLayoutKey(fields.Select(static field => (field.Name, field.Type)))));

            cell.ValueType = ExcelCellValueType.Error;
            cell.ValueText = "#VALUE!";
            cell.ValueMetadataIndex = metadataIndex;
            cell.InlineString = default;
            return true;
        }

        /// <summary>Adds the errors of an imported workbook, so that the first one gets value-metadata index 1.</summary>
        internal static void AddImportedErrors(OfficeXmlNode metadata, OfficeXmlNode values, OfficeXmlNode structures, IReadOnlyList<RichValueError> errors) {
            AddImportedValueBlocks(metadata, AppendRichValues(values, structures, errors));
        }

        /// <summary>Adds a value-metadata block for each zero-based rich value to metadata without any, so that the first one gets index 1.</summary>
        internal static void AddImportedValueBlocks(OfficeXmlNode metadata, IReadOnlyList<uint> richValues) {
            uint typeIndex = EnsureRichValueMetadataType(metadata);
            OfficeXmlNode future = EnsureFutureMetadata(metadata, RichValueMetadataName);
            OfficeXmlNode blocks = GetOrCreateMetadataChild(metadata, "valueMetadata");
            for (int index = 0; index < richValues.Count; index++) {
                AppendValueBlock(future, richValues[index]);
                AppendMetadataBlock(blocks, typeIndex, (uint)index);
            }
            future.SetUInt32Attribute("count", (uint)richValues.Count);
            blocks.SetUInt32Attribute("count", (uint)richValues.Count);
        }

        /// <summary>Adds a rich value for each error without looking for one that is there already, and returns their zero-based indexes.</summary>
        internal static IReadOnlyList<uint> AppendRichValues(OfficeXmlNode values, OfficeXmlNode structures, IReadOnlyList<RichValueError> errors) {
            var layouts = new Dictionary<string, uint>(StringComparer.Ordinal);
            List<OfficeXmlNode> existing = RichElements(structures, "s");
            for (int index = 0; index < existing.Count; index++) {
                if (existing[index].Attribute("t") != "_error") continue;
                string layout = RichValueError.CreateLayoutKey(RichValueErrorLookup.ReadLayout(RichElements(existing[index], "k")));
                if (!layouts.ContainsKey(layout)) layouts.Add(layout, (uint)index);
            }
            uint structureCount = (uint)existing.Count, valueCount = (uint)RichElements(values, "rv").Count;
            var added = new List<uint>(errors.Count);
            foreach (RichValueError error in errors) {
                if (!layouts.TryGetValue(error.LayoutKey, out uint structure)) {
                    layouts.Add(error.LayoutKey, structure = structureCount++);
                    AppendRichStructure(structures, error.Fields);
                }
                AppendRichValue(values, structure, error.Fields);
                added.Add(valueCount++);
            }
            values.SetUInt32Attribute("count", valueCount);
            structures.SetUInt32Attribute("count", structureCount);
            return added;
        }

        internal static void AppendRichStructure(OfficeXmlNode structures, IReadOnlyList<(string Name, string Type, string Value)> fields) {
            OfficeXmlNode structure = structures.Append(structures.CreateElement(RichValueErrorLookup.RichData, "s", "xlrd"));
            structure.SetAttribute("t", "_error");
            foreach (var field in fields) {
                OfficeXmlNode key = structure.Append(structure.CreateElement(RichValueErrorLookup.RichData, "k", "xlrd"));
                key.SetAttribute("n", field.Name);
                key.SetAttribute("t", field.Type);
            }
        }

        internal static void AppendRichValue(OfficeXmlNode values, uint structure, IReadOnlyList<(string Name, string Type, string Value)> fields) {
            OfficeXmlNode value = values.Append(values.CreateElement(RichValueErrorLookup.RichData, "rv", "xlrd"));
            value.SetUInt32Attribute("s", structure);
            foreach (var field in fields) value.Append(value.CreateElement(RichValueErrorLookup.RichData, "v", "xlrd")).SetInnerText(field.Value);
        }

        internal static void AppendValueBlock(OfficeXmlNode future, uint value) {
            OfficeXmlNode block = future.Append(future.CreateElement(WorksheetMarkup, "bk"));
            OfficeXmlNode extensions = block.Append(block.CreateElement(WorksheetMarkup, "extLst"));
            OfficeXmlNode extension = extensions.Append(extensions.CreateElement(WorksheetMarkup, "ext"));
            extension.SetAttribute("uri", RichValueMetadataExtensionUri);
            extension.Append(extension.CreateElement(RichValueErrorLookup.RichData, "rvb", "xlrd")).SetUInt32Attribute("i", value);
        }

        internal static void AppendMetadataBlock(OfficeXmlNode blocks, uint type, uint value) {
            OfficeXmlNode block = blocks.Append(blocks.CreateElement(WorksheetMarkup, "bk"));
            OfficeXmlNode record = block.Append(block.CreateElement(WorksheetMarkup, "rc"));
            record.SetUInt32Attribute("t", type);
            record.SetUInt32Attribute("v", value);
        }

        internal static List<OfficeXmlNode> RichElements(OfficeXmlNode root, string name) {
            var elements = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode element in root.Children()) {
                if (element.Is(RichValueErrorLookup.RichData, name)) elements.Add(element);
            }
            return elements;
        }
    }
}
