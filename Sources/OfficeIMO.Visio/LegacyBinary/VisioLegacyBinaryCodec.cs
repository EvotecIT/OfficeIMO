using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Legacy;
using OfficeIMO.Visio.Legacy;

namespace OfficeIMO.Visio {
    // The binary adapter projects cached ShapeSheet values into the existing XML/model loader.
    // Native formulas and unsupported carriers never become executable model behavior.
    internal sealed partial class VisioLegacyBinaryCodec {
        private static readonly XNamespace Ns = VisioLegacyXmlCodec.Legacy;
        private readonly VisioBinaryContainer _container;
        private readonly VsdImportOptions _options;
        private readonly CancellationToken _token;
        private readonly Dictionary<uint, int> _unmapped = new();
        private readonly List<OfficeCompatibilityFinding> _findings = new();
        private readonly Dictionary<(uint Master, uint Shape), int[]> _masterRows = new();
        private int _items, _characters, _pictureBytes;
        private long _resourceBytes;
        private bool _embeddedObjects;

        internal VisioLegacyBinaryCodec(byte[] source, VsdImportOptions options, CancellationToken token) {
            _options = options; _token = token; _container = new(source, options, token);
        }

        internal XDocument Read() {
            var root = _container.ReadRoot();
            if (root.Type != 0x14) throw new InvalidDataException("Binary Visio has no document trailer pointer.");
            var document = new XElement(Ns + "VisioDocument", new XAttribute("version", "11.0"));
            foreach (var node in root.Children.Where(node => node.Type == NameTable)) ReadNames(node);
            foreach (var node in root.Children) {
                _token.ThrowIfCancellationRequested();
                if (node.Type == 0x16) document.Add(ReadColors(node));
                if (node.Type == 0xd8) document.Add(ReadFonts(node));
                if (node.Type == 0x1a) document.Add(ReadStyles(node));
            }
            var masters = new XElement(Ns + "Masters");
            var pages = new XElement(Ns + "Pages");
            // Shapes on pages are read against the masters they come from.
            foreach (var group in root.Children.Where(node => node.Type == 0x1d)) {
                var names = ReadNameList(group);
                foreach (var master in group.Children.Where(child => child.Type == 0x1e)) masters.Add(ReadMaster(master, names));
            }
            foreach (var group in root.Children.Where(node => node.Type == 0x27)) {
                var names = ReadNameList(group);
                foreach (var page in group.Children.Where(child => child.Type == 0x15)) pages.Add(ReadPage(page, names));
            }
            if (_items == 0) throw new InvalidDataException("Binary Visio has no shapes in the supported cached profile.");
            document.Add(masters, pages);
            return new XDocument(document);
        }

        internal LegacyImportReport CreateReport(VisioXmlConversionReport normalization) {
            _findings.Add(new OfficeCompatibilityFinding("VSD_CACHED_RECONSTRUCTION", "ShapeSheet",
                "Version 11 cached transforms, supported geometry, styles and text are reconstructed. Native formulas, recalculation, advanced styling and binary carriers are not preserved; this is an editable conversion rather than binary round-trip support.",
                OfficeCompatibilityState.Approximated, OfficeDiagnosticSeverity.Warning,
                OfficeCompatibilityImpacts.Editability | OfficeCompatibilityImpacts.Behavioral | OfficeCompatibilityImpacts.Visual, representsLoss: true));
            foreach (var entry in _unmapped.OrderBy(pair => pair.Key))
                _findings.Add(new OfficeCompatibilityFinding("VSD_RECORD_OMITTED", "BinaryRecord",
                    $"Record type 0x{entry.Key:X} is outside the cached import profile ({entry.Value} records).",
                    OfficeCompatibilityState.Dropped, OfficeDiagnosticSeverity.Warning,
                    OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Visual, representsLoss: true,
                    sourceLocation: "record:0x" + entry.Key.ToString("X", CultureInfo.InvariantCulture)));
            foreach (var diagnostic in normalization.Diagnostics)
                _findings.Add(new OfficeCompatibilityFinding(diagnostic.Code, "ModelProjection", diagnostic.Message,
                    diagnostic.LossKind == OfficeConversionLossKind.Omission ? OfficeCompatibilityState.Dropped : OfficeCompatibilityState.Approximated,
                    OfficeDiagnosticSeverity.Warning, OfficeCompatibilityImpacts.Visual | OfficeCompatibilityImpacts.Editability,
                    representsLoss: diagnostic.LossKind != OfficeConversionLossKind.None, sourceLocation: diagnostic.Location));
            LegacyInertContentKinds inert = LegacyInertContentKinds.None;
            foreach (var entry in _container.DirectoryEntries) {
                string name = entry.Name;
                if (name.IndexOf("VBA", StringComparison.OrdinalIgnoreCase) >= 0 || name.Equals("_VBA_PROJECT", StringComparison.OrdinalIgnoreCase))
                    inert |= LegacyInertContentKinds.Macros;
                if (name.IndexOf("ObjectPool", StringComparison.OrdinalIgnoreCase) >= 0)
                    inert |= LegacyInertContentKinds.EmbeddedObjects;
            }
            if (_unmapped.ContainsKey(0x1f) || _embeddedObjects || normalization.KeepsEmbeddedObjects) inert |= LegacyInertContentKinds.EmbeddedObjects;
            if (_unmapped.ContainsKey(0xc4)) inert |= LegacyInertContentKinds.ExternalLinks;
            return new LegacyImportReport("visio-binary-v11", LegacyImportQuality.Structured, _findings, inert, _items);
        }

        private List<VisioBinaryChunks.Chunk> Chunks(VisioBinaryContainer.Node node) {
            var chunks = new List<VisioBinaryChunks.Chunk>();
            if ((node.Format >> 4) == 5) AddNested(node, chunks);
            else if ((node.Format >> 4) is 8 or 12 or 13) chunks.AddRange(VisioBinaryChunks.Read(node, _container, _options.MaxDepth));
            else throw new InvalidDataException("Binary Visio shape content is not a record stream.");
            return Ordered(chunks);
        }

        /// <summary>Pictures and objects keep each record in a stream of its own. Lists already have their members in order.</summary>
        private void AddNested(VisioBinaryContainer.Node node, List<VisioBinaryChunks.Chunk> chunks) {
            _token.ThrowIfCancellationRequested();
            int length = node.Data.Length - node.Shift;
            if (length > 0) {
                // A compressed record starts with its length and may be padded.
                if (node.Shift == 4 && (node.Format >> 4) != 5) length = Math.Min(length, VisioBinaryData.Size(node.Data, 0));
                chunks.Add(new VisioBinaryChunks.Chunk(node.Type, node.Id, 0, node.Data, node.Shift, length));
            }
            foreach (var child in node.Children) AddNested(child, chunks);
        }

        /// <summary>Rows are stored in the order they were added; the list before them has the order they are drawn in.</summary>
        private List<VisioBinaryChunks.Chunk> Ordered(List<VisioBinaryChunks.Chunk> chunks) {
            for (int index = 0; index < chunks.Count; index++) {
                var list = chunks[index];
                if (list.Type is not (0x65 or 0x6c or 0x69 or 0x6a) || list.Level == 0) continue;
                int end = index + 1;
                while (end < chunks.Count && chunks[end].Level > list.Level) end++;
                var positions = new Dictionary<uint, int>();
                foreach (uint id in list.Order(_container)) if (!positions.ContainsKey(id)) positions.Add(id, positions.Count);
                var rows = chunks.GetRange(index + 1, end - index - 1);
                var ordered = rows.OrderBy(row => positions.TryGetValue(row.Id, out int position) ? position : int.MaxValue).ToList();
                for (int row = 0; row < ordered.Count; row++) chunks[index + 1 + row] = ordered[row];
                index = end - 1;
            }
            return chunks;
        }
        private void Item() {
            _token.ThrowIfCancellationRequested();
            if (++_items > _options.Limits.MaxItems) throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxItems", _options.Limits.MaxItems, message: "Binary Visio projected-item budget exceeded.");
        }
        private string Text(string value) {
            if (value.Length > _options.Limits.MaxTextCharacters - _characters) throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxTextCharacters", _options.Limits.MaxTextCharacters, message: "Binary Visio text budget exceeded.");
            _characters += value.Length;
            return value;
        }
        private void Unmapped(uint type) { _unmapped.TryGetValue(type, out int count); _unmapped[type] = count + 1; }
        private static XElement Cell(string name, double value) => new(Ns + name, OfficeIMO.Core.Internal.OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture));
        private static XElement Cell(string name, string value) => new(Ns + name, value);
        private static XAttribute Id(uint value) => new("ID", value.ToString(CultureInfo.InvariantCulture));
    }
}
