using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// The errors such as #SPILL! that the metadata of a workbook holds, by index for reading and by content for adding more.
    /// It belongs to one state of the three parts, which <see cref="IsCurrent"/> checks, and follows the errors it adds itself.
    /// </summary>
    internal sealed class RichValueErrorIndex {
        private readonly OfficeXmlNode _metadata, _values, _structures;
        private int _metadataVersion, _valuesVersion, _structuresVersion;
        private RichValueErrorLookup? _lookup;
        private Contents? _contents;

        internal RichValueErrorIndex(OfficeXmlNode metadata, OfficeXmlNode values, OfficeXmlNode structures, RichValueErrorLookup? lookup = null) {
            _metadata = metadata;
            _values = values;
            _structures = structures;
            _lookup = lookup;
            NoteVersions();
        }

        /// <summary>Whether the parts are the ones this index was built from and nothing else changed them since.</summary>
        internal bool IsCurrent(OfficeXmlNode metadata, OfficeXmlNode values, OfficeXmlNode structures) =>
            metadata == _metadata && values == _values && structures == _structures
            && Version(metadata) == _metadataVersion && Version(values) == _valuesVersion && Version(structures) == _structuresVersion;

        internal RichValueErrorLookup GetLookup(ExcelPartRef workbook) => _lookup ??= RichValueErrorLookup.FromWorkbook(workbook);

        /// <summary>The one-based value-metadata block that names an error, which is added when there is none.</summary>
        internal uint GetOrAdd(RichValueError error) {
            if (_contents?.Blocks.TryGetValue(error.Key, out uint known) == true) return known;
            uint type = ExcelSheet.EnsureRichValueMetadataType(_metadata);
            OfficeXmlNode future = ExcelSheet.EnsureFutureMetadata(_metadata, ExcelSheet.RichValueMetadataName);
            OfficeXmlNode blocks = ExcelSheet.GetOrCreateMetadataChild(_metadata, "valueMetadata");
            uint block = (_contents ??= new Contents(_values, _structures, future, blocks, type)).GetOrAdd(error);
            _lookup?.Add(block, error);
            NoteVersions();
            return block;
        }

        private void NoteVersions() {
            _metadataVersion = Version(_metadata);
            _valuesVersion = Version(_values);
            _structuresVersion = Version(_structures);
        }

        private static int Version(OfficeXmlNode node) => node.Tree?.Version ?? 0;

        /// <summary>What the parts hold, so that a new error needs no search through them.</summary>
        private sealed class Contents {
            private readonly OfficeXmlNode _values, _structures, _future, _blocks;
            private readonly uint _type;
            // By content, the first structure, rich value, future block and value block with it.
            private readonly Dictionary<string, uint> _structureIndexes = new(StringComparer.Ordinal);
            private readonly Dictionary<(uint Structure, string Text), uint> _valueIndexes = new();
            private readonly Dictionary<uint, uint> _futureIndexes = new(), _blockIndexes = new();
            private uint _structureCount, _valueCount, _futureCount, _blockCount;

            internal Contents(OfficeXmlNode values, OfficeXmlNode structures, OfficeXmlNode future, OfficeXmlNode blocks, uint type) {
                (_values, _structures, _future, _blocks, _type) = (values, structures, future, blocks, type);
                foreach (OfficeXmlNode structure in ExcelSheet.RichElements(structures, "s")) {
                    if (structure.Attribute("t") == "_error") {
                        AddFirst(_structureIndexes, RichValueError.CreateLayoutKey(RichValueErrorLookup.ReadLayout(ExcelSheet.RichElements(structure, "k"))), _structureCount);
                    }
                    _structureCount++;
                }
                foreach (OfficeXmlNode value in ExcelSheet.RichElements(values, "rv")) {
                    if (value.UInt32Attribute("s") is uint structure) AddFirst(_valueIndexes, (structure, Text(ExcelSheet.RichElements(value, "v").Select(static field => field.InnerText))), _valueCount);
                    _valueCount++;
                }
                foreach (OfficeXmlNode block in future.Children(OfficeXmlNamespaces.SpreadsheetML, "bk")) {
                    if (RichValueErrorLookup.FindValueBlock(block).UInt32Attribute("i") is uint value) AddFirst(_futureIndexes, value, _futureCount);
                    _futureCount++;
                }
                foreach (OfficeXmlNode block in blocks.Children(OfficeXmlNamespaces.SpreadsheetML, "bk")) {
                    OfficeXmlNode record = block.Child(OfficeXmlNamespaces.SpreadsheetML, "rc");
                    if (block.Children(OfficeXmlNamespaces.SpreadsheetML, "rc").Count == 1 && record.UInt32Attribute("t") == type
                        && record.UInt32Attribute("v") is uint value) AddFirst(_blockIndexes, value, _blockCount);
                    _blockCount++;
                }
            }

            /// <summary>The one-based blocks of the errors asked for so far, by <see cref="RichValueError.Key"/>.</summary>
            internal Dictionary<string, uint> Blocks { get; } = new(StringComparer.Ordinal);

            internal uint GetOrAdd(RichValueError error) {
                uint structure = GetOrAdd(_structureIndexes, error.LayoutKey, ref _structureCount, _structures, () => ExcelSheet.AppendRichStructure(_structures, error.Fields));
                uint value = GetOrAdd(_valueIndexes, (structure, Text(error.Fields.Select(static field => field.Value))), ref _valueCount, _values,
                    () => ExcelSheet.AppendRichValue(_values, structure, error.Fields));
                uint future = GetOrAdd(_futureIndexes, value, ref _futureCount, _future, () => ExcelSheet.AppendValueBlock(_future, value));
                uint block = GetOrAdd(_blockIndexes, future, ref _blockCount, _blocks, () => ExcelSheet.AppendMetadataBlock(_blocks, _type, future)) + 1U;
                Blocks.Add(error.Key, block);
                return block;
            }

            private static uint GetOrAdd<TKey>(Dictionary<TKey, uint> indexes, TKey key, ref uint count, OfficeXmlNode owner, Action append) where TKey : notnull {
                if (!indexes.TryGetValue(key, out uint index)) {
                    append();
                    indexes.Add(key, index = count++);
                }
                owner.SetUInt32Attribute("count", count);
                return index;
            }

            private static void AddFirst<TKey>(Dictionary<TKey, uint> indexes, TKey key, uint index) where TKey : notnull {
                if (!indexes.ContainsKey(key)) indexes.Add(key, index);
            }

            private static string Text(IEnumerable<string> values) => string.Join("\u0001", values);
        }
    }
}
