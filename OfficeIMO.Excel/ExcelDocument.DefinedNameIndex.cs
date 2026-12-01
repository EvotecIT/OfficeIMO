using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private DefinedNameIndex? _definedNameIndex;

        /// <summary>
        /// Finds the defined names a new definition replaces: same name, compared case-insensitively, and same scope.
        /// Names set one after another look them up in an index instead of walking every definition.
        /// </summary>
        private List<OfficeXmlNode> FindReplacedDefinedNames(OfficeXmlNode definedNames, string name, uint? sheetIndex) {
            if (_openXmlDocumentExposed) {
                return definedNames.Children(DefinedNameMarkup, "definedName").ToList().Where(definition => IsSameDefinedName(definition, name, sheetIndex)).ToList();
            }

            DefinedNameIndex? index = _definedNameIndex;
            if (index == null || !index.IsCurrent(definedNames)) {
                index = new DefinedNameIndex(definedNames);
                _definedNameIndex = index;
            }
            return index.Find(name, sheetIndex);
        }

        /// <summary>Records a definition just appended after <paramref name="previousLastChild"/>, so the index stays current.</summary>
        private void RecordAppendedDefinedName(OfficeXmlNode definedNames, OfficeXmlNode previousLastChild, OfficeXmlNode definition) {
            DefinedNameIndex? index = _definedNameIndex;
            if (index != null && index.List == definedNames && index.LastChild == previousLastChild) {
                index.Appended(definition);
            }
        }

        /// <summary>Keeps the index current after definitions it returned were removed; it drops them on the next lookup.</summary>
        private void RecordRemovedDefinedNames(OfficeXmlNode definedNames) {
            DefinedNameIndex? index = _definedNameIndex;
            if (index != null && index.List == definedNames) index.Removed();
        }

        private static bool IsSameDefinedName(OfficeXmlNode definition, string name, uint? sheetIndex)
            => string.Equals(definition.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)
                && definition.UInt32Attribute("localSheetId") == sheetIndex;

        /// <summary>
        /// The definitions of a definedNames list by name. It serves while the list and its last child are the ones it
        /// was built or last appended with; workbook code adds definitions only by appending, and every hit is checked
        /// against the live element, so definitions removed, renamed or rescoped since drop out.
        /// </summary>
        private sealed class DefinedNameIndex {
            private readonly Dictionary<string, List<OfficeXmlNode>> _byName = new(StringComparer.OrdinalIgnoreCase);
            private int _entries;
            private int _entriesAfterPrune;

            internal DefinedNameIndex(OfficeXmlNode list) {
                List = list;
                foreach (OfficeXmlNode definition in list.Children(DefinedNameMarkup, "definedName").ToList()) Add(definition);
                LastChild = list.LastChild;
                _entriesAfterPrune = _entries;
            }

            internal OfficeXmlNode List { get; }
            internal OfficeXmlNode LastChild { get; private set; }

            internal bool IsCurrent(OfficeXmlNode list) => List == list && LastChild == list.LastChild;

            internal void Removed() => LastChild = List.LastChild;

            internal void Appended(OfficeXmlNode definition) {
                Add(definition);
                LastChild = definition;
                // Definitions removed elsewhere stay in their bucket until their name is looked up again;
                // dropping them once the index doubles keeps its size proportional to the live list.
                if (_entries > 2 * _entriesAfterPrune + 16) Prune();
            }

            private void Prune() {
                _entries = 0;
                var emptied = new List<string>();
                foreach (KeyValuePair<string, List<OfficeXmlNode>> bucket in _byName) {
                    bucket.Value.RemoveAll(definition => definition.Parent != List
                        || !string.Equals(definition.Attribute("name"), bucket.Key, StringComparison.OrdinalIgnoreCase));
                    if (bucket.Value.Count == 0) emptied.Add(bucket.Key);
                    _entries += bucket.Value.Count;
                }
                foreach (string key in emptied) _byName.Remove(key);
                _entriesAfterPrune = _entries;
            }

            internal List<OfficeXmlNode> Find(string name, uint? sheetIndex) {
                var found = new List<OfficeXmlNode>();
                if (!_byName.TryGetValue(name, out List<OfficeXmlNode>? definitions)) return found;
                _entries -= definitions.RemoveAll(definition => definition.Parent != List
                    || !string.Equals(definition.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));
                foreach (OfficeXmlNode definition in definitions) {
                    if (IsSameDefinedName(definition, name, sheetIndex)) found.Add(definition);
                }
                return found;
            }

            private void Add(OfficeXmlNode definition) {
                string key = definition.Attribute("name") ?? string.Empty;
                if (!_byName.TryGetValue(key, out List<OfficeXmlNode>? definitions)) {
                    definitions = new List<OfficeXmlNode>(1);
                    _byName.Add(key, definitions);
                }
                definitions.Add(definition);
                _entries++;
            }
        }
    }
}
