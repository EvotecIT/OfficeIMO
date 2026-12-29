using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    // One lookup serves object-model and forward-only cached reads. Only calculation adds to the one of its workbook.
    // Unknown rich values retain their ordinary cell fallback and package data.
    internal sealed class RichValueErrorLookup {
        internal static RichValueErrorLookup Empty => new RichValueErrorLookup(new Dictionary<uint, RichValueError>());
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        internal const string RichData = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
        private const string RichValueExtension = "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}";
        private const int MaxEntries = 100_000;
        internal const int MaximumPartBytes = 16 * 1024 * 1024;
        private readonly Dictionary<uint, RichValueError> _errors;

        private RichValueErrorLookup(Dictionary<uint, RichValueError> errors) { _errors = errors; }
        internal string? Resolve(string? index, string? fallback) =>
            uint.TryParse(index, NumberStyles.None, CultureInfo.InvariantCulture, out uint parsed)
                ? Resolve(parsed, fallback) : fallback;
        internal string? Resolve(uint index, string? fallback) =>
            fallback != null && _errors.TryGetValue(index, out RichValueError? error) ? error.Text ?? fallback : fallback;

        internal void Add(uint index, RichValueError error) => _errors[index] = error;

        /// <summary>The error a one-based value-metadata index names, or null when it names something else.</summary>
        internal RichValueError? Find(uint? index) => index is uint value && _errors.TryGetValue(value, out RichValueError? error) ? error : null;

        internal static RichValueErrorLookup FromWorkbook(ExcelPartRef workbook, int maximumPartBytes = MaximumPartBytes) {
            ExcelPartRef metadata = workbook.FindWorkbookPart(ExcelReadWorkbookParts.Metadata);
            ExcelPartRef values = workbook.FindWorkbookPart(ExcelReadWorkbookParts.RichValues);
            ExcelPartRef structures = workbook.FindWorkbookPart(ExcelReadWorkbookParts.RichStructures);
            if (metadata.IsNone || values.IsNone || structures.IsNone) return Empty;
            foreach (ExcelPartRef part in new[] { metadata, values, structures }) {
                using Stream stream = part.OpenRead();
                CheckPartLength(stream.Length, maximumPartBytes);
            }
            return FromRoots(metadata.Root, values.Root, structures.Root);
        }

        internal static void CheckPartLength(long length, int maximumPartBytes) {
            if (length > maximumPartBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMetadataPartBytes", maximumPartBytes, message: $"Rich-value metadata exceeds its {maximumPartBytes}-byte part limit.");
        }

        /// <summary>The errors of the workbook, or none when its metadata is damaged or too large to read. <see cref="HoldsOnlyErrors"/> is false then.</summary>
        internal static RichValueErrorLookup TryFromWorkbook(ExcelPartRef workbook) => TryRead(() => FromWorkbook(workbook), Empty);

        private static T TryRead<T>(Func<T> read, T unreadable) {
            try {
                return read();
            } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidDataException or System.Xml.XmlException) {
                return unreadable;
            }
        }

        /// <summary>
        /// Whether the workbook's cell metadata holds nothing but dynamic arrays and errors that can all be read, and no
        /// pictures or linked data.
        /// </summary>
        internal static bool HoldsOnlyErrors(ExcelPartRef workbook) => TryRead(() => {
            ExcelPartRef metadata = workbook.FirstPartOfKind(ExcelPartKind.CellMetadata);
            List<string?> types = metadata.IsNone ? new List<string?>() : metadata.Root.Child(Spreadsheet, "metadataTypes")
                .Children(Spreadsheet, "metadataType").ToList().ConvertAll(static type => type.Attribute("name"));
            if (types.Any(static type => type is not ("XLRICHVALUE" or ExcelCellMetadataIndex.DynamicArrayType))) return false;
            ExcelPartRef structures = workbook.FirstPartOfKind(ExcelPartKind.RichValueStructures);
            if (structures.IsNone) return workbook.FirstPartOfKind(ExcelPartKind.RichValues).IsNone && !types.Contains("XLRICHVALUE");
            return !metadata.IsNone
                && FromWorkbook(workbook)._errors.Count == metadata.Root.Child(Spreadsheet, "valueMetadata").Children(Spreadsheet, "bk").Count
                && RichElementsAreErrors(structures.Root);
        }, unreadable: false);

        private static bool RichElementsAreErrors(OfficeXmlNode structures) => Bounded(structures, "s", rich: true).All(structure =>
            structure.Attribute("t") == "_error" && Bounded(structure, "k", rich: true) is var keys
            && HasErrorLayout(keys) && keys.All(static key => RichValueError.IsPlainType(key.Attribute("t"))));

        /// <summary>Whether a workbook part belongs to the cell metadata of dynamic arrays and errors, if <see cref="HoldsOnlyErrors"/> holds.</summary>
        internal static bool IsErrorPart(ExcelPartRef part) => part.Kind is ExcelPartKind.CellMetadata or ExcelPartKind.RichValues or ExcelPartKind.RichValueStructures
            // General display settings of rich values, which Excel writes again.
            || part.NormalizedRelationshipType == "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes";

        private static bool HasErrorLayout(OfficeXmlNode[] keys) =>
            keys.Count(static key => key.Attribute("n") == "errorType") == 1
            && keys.Any(static key => key.Attribute("n") == "errorType" && key.Attribute("t") == "i");

        internal static RichValueErrorLookup FromRoots(OfficeXmlNode metadata, OfficeXmlNode values, OfficeXmlNode structures) {
            if (!metadata.Is(Spreadsheet, "metadata") || !values.Is(RichData, "rvData") || !structures.Is(RichData, "rvStructures")) return Empty;
            OfficeXmlNode[] types = Bounded(metadata.Child(Spreadsheet, "metadataTypes"), "metadataType");
            OfficeXmlNode[] blocks = Bounded(metadata.Child(Spreadsheet, "valueMetadata"), "bk");
            OfficeXmlNode richMetadata = default;
            foreach (OfficeXmlNode futureMetadata in metadata.Children(Spreadsheet, "futureMetadata")) {
                if (futureMetadata.Attribute("name") == "XLRICHVALUE") {
                    richMetadata = futureMetadata;
                    break;
                }
            }
            OfficeXmlNode[] future = Bounded(richMetadata, "bk");
            Func<uint, RichValueError?> decodeValue = CreateDecoder(values, structures);
            var errors = new Dictionary<uint, RichValueError>();
            // References may alias the same large payload. Cache successful and failed
            // decodes for this operation only, so editable roots remain observable later.
            var futureErrors = new Dictionary<uint, RichValueError?>();
            RichValueError? DecodeFuture(uint futureIndex) {
                if (futureErrors.TryGetValue(futureIndex, out RichValueError? cached)) return cached;
                OfficeXmlNode valueBlock = FindValueBlock(future[futureIndex]);
                RichValueError? error = valueBlock.Exists && TryIndex(valueBlock, "i", out uint valueIndex) ? decodeValue(valueIndex) : null;
                futureErrors.Add(futureIndex, error);
                return error;
            }
            for (int i = 0; i < blocks.Length; i++) {
                foreach (OfficeXmlNode record in blocks[i].Children(Spreadsheet, "rc")) {
                    if (!TryIndex(record, "t", out uint type) || type == 0 || type > types.Length
                        || types[type - 1].Attribute("name") != "XLRICHVALUE"
                        || !TryIndex(record, "v", out uint futureIndex) || futureIndex >= future.Length) continue;
                    RichValueError? error = DecodeFuture(futureIndex);
                    if (error != null) errors[(uint)i + 1] = error;
                }
            }
            return new RichValueErrorLookup(errors);
        }

        /// <summary>Throws when the rich values are damaged: another root, a wrong count, a reference to an entry that isn't there, or fields that don't fit the structure.</summary>
        internal static void CheckReferences(OfficeXmlNode values, OfficeXmlNode structures, IEnumerable<uint?> usedValues) {
            OfficeXmlNode[] richValues = Bounded(values, "rv", rich: true);
            int[] fieldCounts = Bounded(structures, "s", rich: true).Select(static structure => Bounded(structure, "k", rich: true).Length).ToArray();
            uint structureCount = (uint)fieldCounts.Length;
            if (!values.Is(RichData, "rvData") || !structures.Is(RichData, "rvStructures")
                || (values.UInt32Attribute("count") ?? (uint)richValues.Length) != (uint)richValues.Length
                || (structures.UInt32Attribute("count") ?? structureCount) != structureCount
                || usedValues.Any(value => value >= (uint)richValues.Length)
                || richValues.Any(value => !TryIndex(value, "s", out uint structure) || structure >= structureCount
                    || Bounded(value, "v", rich: true).Length != fieldCounts[structure])) {
                throw new InvalidDataException("The rich values have a wrong count, name an entry that isn't there or don't fit their structure.");
            }
        }

        /// <summary>Reads errors by the zero-based index of their rich value. Anything else gives null.</summary>
        internal static Func<uint, RichValueError?> CreateDecoder(OfficeXmlNode values, OfficeXmlNode structures) {
            OfficeXmlNode[] richValues = Bounded(values, "rv", rich: true);
            OfficeXmlNode[] richStructures = Bounded(structures, "s", rich: true);
            var valueErrors = new Dictionary<uint, RichValueError?>();
            var keyLayouts = new Dictionary<uint, ((string Name, string Type)[] Fields, string Key)?>();
            return DecodeValue;

            RichValueError? DecodeValue(uint valueIndex) {
                if (valueIndex >= richValues.Length) return null;
                if (valueErrors.TryGetValue(valueIndex, out RichValueError? cached)) return cached;
                RichValueError? error = null;
                OfficeXmlNode value = richValues[valueIndex];
                if (TryIndex(value, "s", out uint structureIndex) && structureIndex < richStructures.Length) {
                    OfficeXmlNode structure = richStructures[structureIndex];
                    if (structure.Attribute("t") == "_error") {
                        if (!keyLayouts.TryGetValue(structureIndex, out var layout)) {
                            OfficeXmlNode[] keys = Bounded(structure, "k", rich: true);
                            layout = null;
                            if (HasErrorLayout(keys)) {
                                (string Name, string Type)[] fields = ReadLayout(keys);
                                layout = (fields, RichValueError.CreateLayoutKey(fields));
                            }
                            keyLayouts.Add(structureIndex, layout);
                        }
                        OfficeXmlNode[] entries = Bounded(value, "v", rich: true);
                        if (layout is { } known && known.Fields.Length == entries.Length)
                            error = new RichValueError(known.Fields.Select((key, index) => (key.Name, key.Type, entries[index].InnerText)).ToArray(), known.Key);
                    }
                }
                valueErrors.Add(valueIndex, error);
                return error;
            }
        }

        internal static (string Name, string Type)[] ReadLayout(IEnumerable<OfficeXmlNode> keys) =>
            keys.Select(static key => (key.Attribute("n") ?? string.Empty, key.Attribute("t") ?? string.Empty)).ToArray();

        internal static OfficeXmlNode FindValueBlock(OfficeXmlNode futureBlock) {
            foreach (OfficeXmlNode extension in futureBlock.Child(Spreadsheet, "extLst").Children(Spreadsheet, "ext")) {
                if (!string.Equals(extension.Attribute("uri"), RichValueExtension, StringComparison.OrdinalIgnoreCase)) continue;
                OfficeXmlNode value = extension.Child(RichData, "rvb");
                if (value.Exists) return value;
            }
            return default;
        }

        private static bool TryIndex(OfficeXmlNode element, string name, out uint value) =>
            uint.TryParse(element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out value);

        private static OfficeXmlNode[] Bounded(OfficeXmlNode owner, string name, bool rich = false) {
            var children = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in owner.Children()) {
                if (!(rich ? child.Is(RichData, name) : child.Is(Spreadsheet, name))) continue;
                if (children.Count == MaxEntries) throw new InvalidDataException("Rich-value metadata exceeds its 100,000-entry limit.");
                children.Add(child);
            }
            return children.ToArray();
        }
    }
}
