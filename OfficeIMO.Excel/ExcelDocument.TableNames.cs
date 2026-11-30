using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Core.Internal;
using System.IO.Packaging;
using System.Xml;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        /// <summary>
        /// Returns the workbook-level cache of table names and display aliases, initializing it from the current
        /// document if needed. Case-insensitive comparison.
        /// </summary>
        internal HashSet<string> GetOrInitTableNameCache() {
            // Fast path without locking
            if (_tableNameCache != null) return _tableNameCache;

            if (Locking.IsNoLock || (_lock != null && _lock.IsWriteLockHeld)) return Init();
            return Locking.ExecuteWrite(EnsureLock(), Init);

            HashSet<string> Init() {
                if (_tableNameCache != null) return _tableNameCache;
                var names = new HashSet<string>(_tableNameComparer);
                foreach (OfficeXmlNode table in EnumerateTableNameDefinitions()) {
                    string? name = table.Attribute("name");
                    if (!string.IsNullOrEmpty(name)) names.Add(name!);
                    string? display = table.Attribute("displayName");
                    if (!string.IsNullOrEmpty(display)) names.Add(display!);
                }
                return _tableNameCache = names;
            }
        }

        private IEnumerable<OfficeXmlNode> EnumerateTableNameDefinitions() {
            foreach (ExcelPartRef sheet in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.Worksheet)) {
                foreach (ExcelPartRef part in sheet.PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode table = part.Root;
                    if (table.Exists) yield return table;
                }
            }
        }

        /// <summary>
        /// Adds the given table name to the cache. Should be called once the name is finalized.
        /// </summary>
        internal void ReserveTableName(string name) {
            if (string.IsNullOrWhiteSpace(name)) return;
            var cache = GetOrInitTableNameCache();
            cache.Add(name);
        }

        /// <summary>
        /// Removes the given table name from the cache. Intended for future table deletion APIs.
        /// Safe to call even if the cache hasn't been initialized.
        /// </summary>
        internal void RemoveReservedTableName(string name) {
            if (string.IsNullOrWhiteSpace(name)) return;
            if (_tableNameCache == null) return;
            _tableNameCache.Remove(name);
        }

        internal uint AllocateTableId() {
            lock (_tableMetadataLock) {
                if (_nextTableId == null) {
                    uint maxExistingId = 0;
                    foreach (OfficeXmlNode table in EnumerateTableNameDefinitions()) {
                        if (table.Attribute("id") is string value) maxExistingId = Math.Max(maxExistingId, System.Xml.XmlConvert.ToUInt32(value));
                    }

                    _nextTableId = maxExistingId + 1;
                }

                uint tableId = _nextTableId.Value;
                _nextTableId = tableId + 1;
                return tableId;
            }
        }
    }
}
