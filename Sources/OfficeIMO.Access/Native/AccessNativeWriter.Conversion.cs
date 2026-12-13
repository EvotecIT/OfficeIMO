using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private static readonly HashSet<string> AceSupportTables = new HashSet<string>(StringComparer.Ordinal) {
            "MSysComplexColumns", "MSysComplexType_UnsignedByte", "MSysComplexType_Short", "MSysComplexType_Long",
            "MSysComplexType_IEEESingle", "MSysComplexType_IEEEDouble", "MSysComplexType_GUID", "MSysComplexType_Decimal",
            "MSysComplexType_Text", "MSysComplexType_Attachment"
        };

        // A new native catalog has built-in permissions. Reject custom owners, missing
        // access records and extra principals even when presentation losses are allowed.
        internal static void RequireTableCatalog(AccessDocument document, AccessNativeDatabase source, CancellationToken token,
            bool allowSavedQueries = false) {
            byte[] mask = SidMask(source.Snapshot().Take(PageSize).ToArray());
            int Principal(byte[]? bytes) => bytes?.Length == 2 ? (bytes[0] ^ mask[0]) | ((bytes[1] ^ mask[1]) << 8) : -1;
            var tables = new List<int>();
            var relations = new List<int>();
            var support = new HashSet<int>();
            var required = new Dictionary<string, (int Type, int Id, int Parent)>(StringComparer.Ordinal) {
                ["Tables"] = (3, 0x0f000001, 0x0f000000), ["Databases"] = (3, 0x0f000002, 0x0f000000),
                ["Relationships"] = (3, 0x0f000003, 0x0f000000), ["MSysDb"] = (2, 0x10000000, 0x0f000002),
                ["MSysObjects"] = (1, 2, 0x0f000001), ["MSysACEs"] = (1, 3, 0x0f000001),
                ["MSysQueries"] = (1, 4, 0x0f000001), ["MSysRelationships"] = (1, 5, 0x0f000001)
            };
            var ids = new HashSet<int>();
            var modeledTables = document.Tables.Where(t => t.NativeDefinitionPage != null).ToDictionary(t => t.Name, t => t.NativeDefinitionPage!.Value);
            var modeledRelations = new HashSet<string>(document.Relationships.Select(r => r.Name), StringComparer.OrdinalIgnoreCase);
            var desktop = allowSavedQueries && document.ApplicationStreams.Count != 0 ? new DesktopQueryCatalog(document) : null;
            var queries = new Dictionary<string, int>(StringComparer.Ordinal);
            var desktopQueries = new HashSet<int>();
            if (allowSavedQueries) foreach (var query in document.Queries) {
                RequireEditableQuery(document, query);
                if (queries.ContainsKey(query.Name)) throw new NotSupportedException("Duplicate saved query name.");
                queries.Add(query.Name, query.NativeFlags);
            }
            foreach (var entry in document.Catalog) {
                token.ThrowIfCancellationRequested();
                if (!ids.Add(entry.NativeId) || entry.NativePayloads.Count != 0)
                    throw new NotSupportedException("Ambiguous native identifiers or opaque storage prevent this catalog operation.");
                int owner = Principal(entry.Owner?.GetBytes());
                if (entry.NativeType == 1 && entry.Flags == 0 && owner == 0x103 && entry.NativeParentId == 0x0f000001 &&
                    modeledTables.TryGetValue(entry.Name, out int page) && page == entry.NativeId) tables.Add(page);
                else if (entry.NativeType == 5 && queries.TryGetValue(entry.Name, out int flags) && entry.Flags == flags && owner == 0x103 && entry.NativeParentId == 0x0f000001 &&
                    queries.Remove(entry.Name)) {
                    tables.Add(entry.NativeId);
                    if (desktop is { BeforeProject: false }) desktopQueries.Add(entry.NativeId);
                }
                else if (entry.NativeType == 8 && entry.Flags == 0 && owner == 0x103 && entry.NativeParentId == 0x0f000003 &&
                    modeledRelations.Remove(entry.Name)) relations.Add(entry.NativeId);
                else if (entry.Flags == int.MinValue && owner is 0x103 or 0x302 && required.TryGetValue(entry.Name, out var identity) &&
                    entry.NativeType == identity.Type && entry.NativeId == identity.Id && entry.NativeParentId == identity.Parent)
                    required.Remove(entry.Name);
                else if (document.Profile == AccessFormatProfile.Ace12 && entry.NativeType == 1 && entry.Owner == null &&
                    entry.NativeParentId == 0x0f000001 && entry.Flags < 0 && AceSupportTables.Contains(entry.Name) &&
                    document.SystemTables[entry.Name].RowCount == 0)
                    support.Add(entry.NativeId);
                else if (desktop == null || owner != 0x103 || !desktop.Accept(entry))
                    throw new NotSupportedException("The operation requires a qualified local catalog with built-in owners.");
            }
            if (required.Count != 0 || queries.Count != 0 || tables.Count != modeledTables.Count + (allowSavedQueries ? document.Queries.Count : 0) ||
                modeledRelations.Count != 0 || document.SystemTables["MSysQueries"].RowCount !=
                    (allowSavedQueries ? document.Queries.Sum(q => (long)q.NativeRecords.Count) : 0))
                throw new NotSupportedException("The catalog contains definitions outside the table profile.");

            var expected = new HashSet<(int, int, int, bool)>();
            foreach (var row in PermissionRows(tables, relations)) {
                byte[] sid = (byte[])row[1]!;
                expected.Add(((int)row[0]!, sid[0] | (sid[1] << 8), (int)row[2]!, (bool)row[3]!));
            }
            // The Access desktop profile omits ACE complex support table grants.
            if (desktop == null) foreach (int id in support) {
                expected.Add((id, 0x103, 393216, false));
                expected.Add((id, 0x102, 20, false));
            }
            desktop?.AddPermissions(expected, tables, relations, support);
            var permissions = source.Definition(document.SystemTables["MSysACEs"].NativeDefinitionPage!.Value, "MSysACEs", token);
            using var rows = new AccessNativeRowCursor(permissions, token, rowLimit: (long)source.MaxCatalogObjects * 16);
            object Value(string name) => rows.GetValue(permissions.Columns.FindIndex(c => c.Name == name), token)
                ?? throw new InvalidDataException("A permission record is incomplete.");
            while (rows.Read(token)) {
                if (Value("SID") is not byte[] sid) throw new InvalidDataException("A permission principal is unavailable.");
                int principal = desktop != null && sid.Length == 102 ? desktop.StoragePrincipal(sid) : Principal(sid);
                int id = (int)Value("ObjectId");
                int rights = (int)Value("ACM");
                // A query created before the first desktop save retains the original owner grant.
                // Accept either observed grant exactly once for this principal and query only.
                if (principal == 0x103 && rights == 1048319 && desktopQueries.Contains(id)) rights = 983294;
                if (!expected.Remove((id, principal, rights, (bool)Value("FInheritable"))))
                    throw new NotSupportedException("Custom database permissions cannot be reproduced in a new catalog.");
            }
            if (expected.Count != 0) throw new NotSupportedException("The default database permissions are incomplete.");
        }

        internal static int NextAutoNumber(AccessNativeTable table) {
            var definition = table.Database.Page(table.DefinitionPage, 2);
            int last = I32(definition, 20);
            if (last < 0 || I32(definition, 24) != 1 || last == int.MaxValue)
                throw new NotSupportedException("Conversion requires a sequential AutoNumber with a representable next value.");
            return last + 1;
        }
    }
}
