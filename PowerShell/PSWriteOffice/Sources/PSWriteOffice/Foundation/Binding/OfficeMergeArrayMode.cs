using System.Collections;

namespace PSWriteOffice.Foundation;

/// <summary>
/// Binds the list mode of a YAML or TOML merge from the forms a script can write: 'Replace', 'Append', or
/// @{ MergeByKey = 'name' }. The native mode type has only factory members, which scripts cannot reach by type name.
/// </summary>
internal static class OfficeMergeArrayMode {
    internal static OfficeIMO.OfficeListMerge Convert(object? input) {
        if (input is OfficeIMO.OfficeListMerge merge) return merge;
        if (input is string name) {
            if (name.Equals("Replace", StringComparison.OrdinalIgnoreCase)) return OfficeIMO.OfficeListMerge.Replace;
            if (name.Equals("Append", StringComparison.OrdinalIgnoreCase)) return OfficeIMO.OfficeListMerge.Append;
        } else if (input is IDictionary table && table.Count == 1) {
            foreach (DictionaryEntry entry in table) {
                if (entry.Key is string key && key.Equals("MergeByKey", StringComparison.OrdinalIgnoreCase) && OfficeArgumentValue.Unwrap(entry.Value) is string keyName) {
                    return OfficeIMO.OfficeListMerge.MergeByKey(keyName);
                }
            }
        }
        throw new ArgumentException("Use 'Replace', 'Append' or @{ MergeByKey = 'name' }.");
    }
}
