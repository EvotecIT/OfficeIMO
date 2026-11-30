using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Indexes differential-format definitions and keeps their existing IDs stable.</summary>
    internal sealed class ExcelDifferentialFormatIndex {
        private readonly OfficeXmlNode _root;
        private readonly List<OfficeXmlNode> _entries = new();
        private readonly Dictionary<string, uint> _byMarkup = new(StringComparer.Ordinal);
        private OfficeXmlNode _lastEntry;
        private uint? _declaredCount;

        internal ExcelDifferentialFormatIndex(OfficeXmlNode root) {
            _root = root;
        }

        internal OfficeXmlNode Table { get; private set; }

        internal bool CanEdit { get; private set; }

        internal void Refresh() {
            OfficeXmlNode table = ExcelStylesheet.StyleCollection(_root, "dxfs");
            OfficeXmlNode last = LastEntry(table);
            uint? count = table.UInt32Attribute("count");
            if (table == Table && count == _declaredCount && last == _lastEntry) return;

            Table = table;
            _declaredCount = count;
            _lastEntry = last;
            _entries.Clear();
            _byMarkup.Clear();
            CanEdit = table.Exists && table.Parent == _root;
            if (!CanEdit) return;

            OfficeXmlNode extension = ExcelStylesheet.TerminalExtension(table);
            foreach (OfficeXmlNode entry in table.Children()) {
                if (entry == extension) break;
                // The detached stylesheet writer preserves compatibility branches and other wrapped entries.
                if (!entry.Is(OfficeXmlNamespaces.SpreadsheetML, "dxf")) {
                    CanEdit = false;
                    return;
                }
                string key = Markup(entry);
                if (!_byMarkup.ContainsKey(key)) _byMarkup.Add(key, (uint)_entries.Count);
                _entries.Add(entry);
            }
        }

        internal OfficeXmlNode At(uint id) => id < (uint)_entries.Count ? _entries[(int)id] : default;

        internal uint GetOrAppend(OfficeXmlNode candidate, out bool appended) {
            string key = Markup(candidate);
            appended = !_byMarkup.TryGetValue(key, out uint id);
            if (!appended) return id;

            id = (uint)_entries.Count;
            OfficeXmlNode attached = Table.InsertBefore(candidate, ExcelStylesheet.TerminalExtension(Table));
            _entries.Add(attached);
            _byMarkup.Add(key, id);
            _lastEntry = attached;
            _declaredCount = (uint)_entries.Count;
            Table.SetUInt32Attribute("count", _declaredCount.Value);
            return id;
        }

        private static OfficeXmlNode LastEntry(OfficeXmlNode table) {
            OfficeXmlNode extension = ExcelStylesheet.TerminalExtension(table);
            return extension.Exists ? extension.PreviousSibling : table.LastChild;
        }

        private static string Markup(OfficeXmlNode entry) => Encoding.UTF8.GetString(entry.OuterXml());
    }
}