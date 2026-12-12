namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        // Access adds empty application groups and navigation tables on first design save.
        // This profile is for editing existing SELECT rows only, never for catalog reconstruction.
        private sealed class DesktopQueryCatalog {
            private const int StorageSid = 0x10000;
            private readonly HashSet<string> _groups = new HashSet<string>(ApplicationGroups, StringComparer.Ordinal);
            private readonly HashSet<string> _tables = new HashSet<string>(StringComparer.Ordinal) {
                "MSysAccessStorage", "MSysNavPaneGroupCategories", "MSysNavPaneGroups",
                "MSysNavPaneGroupToObjects", "MSysNavPaneObjectIDs"
            };
            private readonly List<(int, int, int, bool)> _permissions = new();
            private byte[]? _storageSid;

            internal bool Accept(AccessCatalogEntry entry) {
                int id = entry.NativeId;
                if (entry.NativeType == 3 && entry.NativeParentId == 0x0f000000 && entry.Flags == 0 && _groups.Remove(entry.Name)) {
                    foreach (int principal in new[] { 0x102, 0x103, 0x402, StorageSid })
                        _permissions.Add((id, principal, 1048575, true));
                    return true;
                }
                if (entry.NativeType != 1 || entry.NativeParentId != 0x0f000001 || entry.Flags != 10 || !_tables.Remove(entry.Name))
                    return false;
                bool storage = entry.Name == "MSysAccessStorage";
                _permissions.Add((id, 0x103, storage ? 1048575 : 393216, false));
                _permissions.Add((id, 0x102, storage ? 1048575 : 244, false));
                _permissions.Add((id, StorageSid, storage ? 1048575 : 64, false));
                return true;
            }

            internal void AddPermissions(HashSet<(int, int, int, bool)> expected) {
                if (_groups.Count != 0 || _tables.Count != 0)
                    throw new NotSupportedException("The Access desktop catalog is incomplete.");
                // Access replaces the Tables container owner entry with an inheritable one.
                expected.Remove((0x0f000001, 0x103, 393217, false));
                expected.Add((0x0f000001, 0x103, 1048319, true));
                expected.UnionWith(_permissions);
                expected.Add((2, StorageSid, 64, false));
                expected.Add((3, StorageSid, 84, false));
            }

            // The producer-specific identifier stays opaque. All occurrences must agree
            // and the complete original permission rows must survive byte for byte.
            internal int StoragePrincipal(byte[] sid) {
                _storageSid ??= sid;
                if (!_storageSid.SequenceEqual(sid)) throw new NotSupportedException("Multiple desktop storage principals.");
                return StorageSid;
            }
        }
    }
}
