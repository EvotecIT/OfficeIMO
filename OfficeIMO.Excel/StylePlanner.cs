using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Plans shared number formats before applying cell data.</summary>
    internal sealed class StylePlanner {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private static readonly string[] Collections = {
            "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"
        };
        private static readonly OfficeXmlChildOrder CollectionOrder = new(
            Enumerable.Repeat(Spreadsheet, Collections.Length).ToArray(), Collections, Enumerable.Range(0, Collections.Length).ToArray());

        private readonly HashSet<string> _formats = new(StringComparer.Ordinal);
        private readonly object _formatsLock = new();
        private Dictionary<string, uint>? _cellFormatIndexByFormat;

        public void NoteNumberFormat(string? format) {
            if (string.IsNullOrWhiteSpace(format)) return;
            lock (_formatsLock) _formats.Add(format!);
        }

        public void ApplyTo(ExcelDocument doc) {
            if (_formats.Count == 0) {
                _cellFormatIndexByFormat = new Dictionary<string, uint>(0, StringComparer.Ordinal);
                return;
            }
            foreach (string format in _formats) ExcelTextValidation.ThrowIfUnpairedSurrogate(format, "numberFormat", "Number format");

            WorkbookPart workbookPart = doc.WorkbookPartRoot;
            WorkbookStylesPart stylesPart = workbookPart.WorkbookStylesPart ?? workbookPart.AddNewPart<WorkbookStylesPart>();
            Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            var indexes = ApplyFormats(OfficeXmlNode.FromSdk(stylesheet));
            stylesheet.Save();
            _cellFormatIndexByFormat = indexes;
        }

        private Dictionary<string, uint> ApplyFormats(OfficeXmlNode styles) {
            EnsureDefaultCollection(styles, "fonts", "font");
            EnsureDefaultCollection(styles, "fills", "fill", defaultFill: true);
            EnsureDefaultCollection(styles, "borders", "border");
            EnsureDefaultCollection(styles, "cellStyleXfs", "xf");
            OfficeXmlNode cellFormats = EnsureDefaultCollection(styles, "cellXfs", "xf", setCount: false);
            if ((ReadUInt32(cellFormats, "count") ?? 0U) == 0U) cellFormats.SetUInt32Attribute("count", 1U);
            OfficeXmlNode numberFormats = styles.GetOrAddChild(Spreadsheet, "numFmts", CollectionOrder);

            uint highestId = 0U;
            uint explicitNumberFormatCount = 0;
            var formatIds = new Dictionary<string, uint>(StringComparer.Ordinal);
            foreach (OfficeXmlNode format in numberFormats.Children(Spreadsheet, "numFmt")) {
                uint id = ReadUInt32(format, "numFmtId")!.Value;
                highestId = Math.Max(highestId, id);
                explicitNumberFormatCount++;
                if (format.Attribute("formatCode") is string formatCode) formatIds[formatCode] = id;
            }
            uint nextId = explicitNumberFormatCount == 0 ? 164U : highestId + 1U;
            uint numberFormatCount = ReadUInt32(numberFormats, "count") ?? explicitNumberFormatCount;

            var existingFormats = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode format in cellFormats.Children(Spreadsheet, "xf")) existingFormats.Add(format);

            uint cellFormatCount = ReadUInt32(cellFormats, "count") ?? (uint)existingFormats.Count;
            var indexes = new Dictionary<string, uint>(_formats.Count, StringComparer.Ordinal);
            OfficeXmlNode lastNumberFormat = TerminalExtension(numberFormats);
            OfficeXmlNode lastCellFormat = TerminalExtension(cellFormats);
            foreach (string format in _formats) {
                if (!formatIds.TryGetValue(format, out uint id)) {
                    id = nextId++;
                    OfficeXmlNode numberFormat = numberFormats.CreateElement(Spreadsheet, "numFmt");
                    numberFormat.SetUInt32Attribute("numFmtId", id);
                    numberFormat.SetAttribute("formatCode", format);
                    numberFormats.InsertBefore(numberFormat, lastNumberFormat);
                    numberFormats.SetUInt32Attribute("count", ++numberFormatCount);
                }
                int formatIndex = existingFormats.FindIndex(format =>
                    ReadUInt32(format, "numFmtId") == id && ReadBoolean(format, "applyNumberFormat"));
                if (formatIndex < 0) {
                    OfficeXmlNode cellFormat = cellFormats.CreateElement(Spreadsheet, "xf");
                    cellFormat.SetUInt32Attribute("numFmtId", id);
                    cellFormat.SetUInt32Attribute("fontId", 0U);
                    cellFormat.SetUInt32Attribute("fillId", 0U);
                    cellFormat.SetUInt32Attribute("borderId", 0U);
                    cellFormat.SetUInt32Attribute("xfId", 0U);
                    cellFormat.SetBooleanAttribute("applyNumberFormat", true);
                    cellFormats.InsertBefore(cellFormat, lastCellFormat);
                    cellFormats.SetUInt32Attribute("count", ++cellFormatCount);
                    formatIndex = existingFormats.Count;
                    existingFormats.Add(cellFormat);
                }
                indexes.Add(format, (uint)formatIndex);
            }
            return indexes;
        }

        private static OfficeXmlNode EnsureDefaultCollection(
            OfficeXmlNode styles, string name, string childName, bool defaultFill = false, bool setCount = true) {
            OfficeXmlNode collection = styles.Child(Spreadsheet, name);
            if (collection.IsNone) {
                collection = styles.AddOrdered(Spreadsheet, name, CollectionOrder);
                OfficeXmlNode child = collection.Append(collection.CreateElement(Spreadsheet, childName));
                if (defaultFill) child.Append(child.CreateElement(Spreadsheet, "patternFill")).SetAttribute("patternType", "none");
            }
            if (setCount && collection.Attribute("count") == null) {
                uint count = 0;
                foreach (OfficeXmlNode _ in collection.Children(Spreadsheet, childName)) count++;
                collection.SetUInt32Attribute("count", count);
            }
            return collection;
        }

        private static OfficeXmlNode TerminalExtension(OfficeXmlNode node) {
            OfficeXmlNode last = node.LastChild;
            return last.Is(Spreadsheet, "extLst") ? last : default;
        }

        private static uint? ReadUInt32(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text ? XmlConvert.ToUInt32(text) : null;

        private static bool ReadBoolean(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text && XmlConvert.ToBoolean(text);

        public bool TryGetCellFormatIndex(string? format, out uint index) {
            index = 0;
            return !string.IsNullOrWhiteSpace(format) && _cellFormatIndexByFormat != null
                && _cellFormatIndexByFormat.TryGetValue(format!, out index);
        }
    }
}
