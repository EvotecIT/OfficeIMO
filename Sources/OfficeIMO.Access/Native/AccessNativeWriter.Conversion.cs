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
        internal static void RequireConversionCatalog(AccessDocument document, AccessNativeDatabase source, CancellationToken token) {
            byte[] mask = SidMask(source.Snapshot().Take(PageSize).ToArray());
            int Principal(byte[]? bytes) => bytes?.Length == 2 ? (bytes[0] ^ mask[0]) | ((bytes[1] ^ mask[1]) << 8) : -1;
            var tables = new List<int>();
            var relations = new List<int>();
            var support = new HashSet<int>();
            var required = new HashSet<string>(StringComparer.Ordinal) {
                "Tables", "Databases", "Relationships", "MSysDb", "MSysObjects", "MSysACEs", "MSysQueries", "MSysRelationships"
            };
            foreach (var entry in document.Catalog) {
                token.ThrowIfCancellationRequested();
                if (entry.NativePayloads.Count != 0) throw new NotSupportedException("Opaque application storage blocks profile conversion.");
                int owner = Principal(entry.Owner?.GetBytes());
                if (entry.NativeType == 1 && entry.Flags == 0 && owner == 0x103) tables.Add(entry.NativeId);
                else if (entry.NativeType == 8 && entry.Flags == 0 && owner == 0x103) relations.Add(entry.NativeId);
                else if (entry.Flags == int.MinValue && owner is 0x103 or 0x302 && required.Remove(entry.Name)) continue;
                else if (document.Profile == AccessFormatProfile.Ace12 && entry.NativeType == 1 && entry.Owner == null &&
                    entry.Flags < 0 && AceSupportTables.Contains(entry.Name) && document.SystemTables[entry.Name].RowCount == 0)
                    support.Add(entry.NativeId);
                else throw new NotSupportedException("Conversion requires a table-only catalog with built-in owners.");
            }
            if (required.Count != 0 || tables.Count != document.Tables.Count || relations.Count != document.Relationships.Count ||
                document.SystemTables["MSysQueries"].RowCount != 0)
                throw new NotSupportedException("The catalog contains definitions outside the table conversion profile.");

            var expected = new HashSet<(int, int, int, bool)>();
            foreach (var row in PermissionRows(tables, relations)) {
                byte[] sid = (byte[])row[1]!;
                expected.Add(((int)row[0]!, sid[0] | (sid[1] << 8), (int)row[2]!, (bool)row[3]!));
            }
            foreach (int id in support) {
                expected.Add((id, 0x103, 393216, false));
                expected.Add((id, 0x102, 20, false));
            }
            using var rows = document.SystemTables["MSysACEs"].OpenDataReader(token);
            while (rows.Read()) {
                if (!expected.Remove(((int)rows["ObjectId"], Principal(rows["SID"] as byte[]), (int)rows["ACM"], (bool)rows["FInheritable"])))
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
