using OfficeIMO.Drawing;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal static bool SupportsUserScalarUpdateProfile(AccessInspection? inspection) => inspection is {
            HeaderSubVersion: 0,
            Profile: AccessFormatProfile.Ace12 or AccessFormatProfile.Ace14 or AccessFormatProfile.Ace16 or AccessFormatProfile.Ace17
        };

        /// <summary>Changes unindexed fields of direct user rows while retaining every native index page.</summary>
        internal static AccessNativeWriter BuildUserScalarUpdates(AccessNativeDatabase database, AccessNativeTable table,
            Dictionary<int, Dictionary<AccessNativeColumn, object?>> changes, long maximumBytes, CancellationToken cancellation) {
            if (!SupportsUserScalarUpdateProfile(database.Document.Inspection) || !database.CanDecode(out _))
                throw new NotSupportedException("Native scalar updates require a qualified unprotected ACE source.");

            AccessNativeIndex primary = ScalarUpdatePrimaryIndex(database, table);
            int keyOrdinal = table.Columns.IndexOf(primary.Columns[0]);
            int fixedWidth = ValidateDenseRowCoordinates(table);
            AccessNativeWriter writer = CopySnapshot(database, maximumBytes, cancellation);
            using (database.PreserveMutationMetadataAllowance()) {
                writer.ApplyUserScalarUpdates(database, table, primary, keyOrdinal, fixedWidth, changes);
            }
            return writer;
        }

        private static AccessNativeIndex ScalarUpdatePrimaryIndex(AccessNativeDatabase database, AccessNativeTable table) {
            AccessNativeIndex[] primaries = table.Indexes.Where(index => index.Type == 1).ToArray();
            if (primaries.Length != 1 || primaries[0].Columns.Length != 1 || primaries[0].Columns[0].Type != 4 ||
                primaries[0].Columns[0].Variable || primaries[0].Columns[0].Size != 4 ||
                primaries[0].Descending[0] || primaries[0].Flags != 0x89)
                throw new NotSupportedException("Native scalar updates require an ascending, required and unique Int32 primary index.");

            int physicalCount = I32(database.Page(table.DefinitionPage, 2), database.Layout.TablePhysicalIndexes);
            if (table.Indexes.GroupBy(index => index.PhysicalDefinitionOffset).Count() != physicalCount ||
                table.Indexes.Select(index => index.RootPage).Distinct().Count() != physicalCount ||
                table.Indexes.Any(index => index.Columns.Length == 0))
                throw new NotSupportedException("Native scalar updates require a complete and unambiguous physical index inventory.");
            return primaries[0];
        }

        private void ApplyUserScalarUpdates(AccessNativeDatabase database, AccessNativeTable table, AccessNativeIndex primary,
            int keyOrdinal, int fixedWidth, Dictionary<int, Dictionary<AccessNativeColumn, object?>> changes) {
            var live = new Dictionary<uint, int>();
            var keys = new HashSet<int>();
            var remaining = new HashSet<int>(changes.Keys);
            var changedPages = new HashSet<int>();
            var replacements = new List<(int Slot, byte[] Bytes, int Growth)>();
            int currentPage = -1;
            using (var cursor = new AccessNativeRowCursor(table, _cancellation)) {
                while (cursor.Read(_cancellation)) {
                    if (cursor.GetValue(keyOrdinal, _cancellation) is not int key || !keys.Add(key))
                        throw new InvalidDataException("The native Access primary key is null, repeated, or invalid.");
                    uint pointer = cursor.CurrentPointer;
                    live.Add(pointer, key);
                    if (!changes.TryGetValue(key, out Dictionary<AccessNativeColumn, object?>? fields)) continue;
                    remaining.Remove(key);

                    int page = checked((int)(pointer >> 8));
                    int slot = (int)(pointer & 255);
                    if (page != currentPage) {
                        ReplaceUserRowsOnPage(table, currentPage, replacements);
                        currentPage = page;
                        changedPages.Add(page);
                    }
                    if ((AccessNativeBinary.U16(database.Page(page, 1), 14 + slot * 2) & 0x4000) != 0)
                        throw new NotSupportedException("Native scalar updates require a direct record.");
                    byte[] replacement = PatchUserScalarRow(database, table, cursor.Current, fixedWidth, fields);
                    replacements.Add((slot, replacement, replacement.Length - cursor.Current.Length));
                }
            }

            ReplaceUserRowsOnPage(table, currentPage, replacements);
            if (remaining.Count != 0) throw new ArgumentException($"No native Access row has primary key {remaining.First()}.");
            ValidateRetainedScalarIndexes(database, table, primary, live);
            RepairUpdatedRowFreeMap(database, table, changedPages);
        }

        private void ReplaceUserRowsOnPage(AccessNativeTable table, int page, List<(int Slot, byte[] Bytes, int Growth)> replacements) {
            // Shrinking a record first lets an expanding neighbor use the released space.
            foreach (var replacement in replacements.OrderBy(row => row.Growth)) {
                _cancellation.ThrowIfCancellationRequested();
                ReplaceDataRow(table, page, replacement.Slot, replacement.Bytes, allowOverflow: false);
            }
            replacements.Clear();
        }

        private byte[] PatchUserScalarRow(AccessNativeDatabase database, AccessNativeTable table, AccessNativeRow row,
            int fixedWidth, Dictionary<AccessNativeColumn, object?> fields) {
            row.ValidateScalarEditLayout(fixedWidth);
            var changes = fields.Select(field => {
                byte[]? payload = EncodeScalarUpdate(field.Key, field.Value);
                bool present = field.Value is bool flag ? flag : field.Value != null;
                return (Column: field.Key, Payload: payload, Present: present, Growth: row.ScalarPayloadGrowth(field.Key, payload?.Length ?? 0));
            }).OrderBy(field => field.Growth).ToArray();

            byte[]? replacement = null;
            foreach (var change in changes) {
                _cancellation.ThrowIfCancellationRequested();
                if (replacement != null)
                    row = new AccessNativeRow(table, new OfficeByteView(replacement), database.MaxValueBytes, metadata: false);
                replacement = row.EditScalarPayload(change.Column, change.Payload, change.Present);
            }
            return replacement!;
        }

        private static byte[]? EncodeScalarUpdate(AccessNativeColumn column, object? value) {
            int width = column.Type switch {
                1 or 2 => 1,
                3 => 2,
                4 or 6 => 4,
                5 or 7 or 8 => 8,
                15 => 16,
                10 when column.Variable && column.Size >= 2 && column.Size <= 510 && (column.Size & 1) == 0 => column.Size,
                _ => 0
            };
            if (width == 0 || column.Size != width || (column.Flags & 0xc4) != 0 || (column.Type == 1 && column.Variable))
                throw new NotSupportedException("The edited field has an unqualified native scalar layout.");
            if (value == null || value is bool) return null;
            if (value is string text) return Unicode.GetBytes(text);

            using var output = new MemoryStream(width);
            using var binary = new BinaryWriter(output);
            WriteFixedField(binary, new Column(column.Name, column.Type, width), value);
            return output.ToArray();
        }

        private void ValidateRetainedScalarIndexes(AccessNativeDatabase database, AccessNativeTable table, AccessNativeIndex primary,
            Dictionary<uint, int> live) {
            foreach (AccessNativeIndex index in table.Indexes.GroupBy(item => item.RootPage).Select(group => group.First())) {
                bool isPrimary = index.RootPage == primary.RootPage;
                var indexed = new HashSet<uint>();
                foreach (byte[] entry in ReadIndexEntries(database, table, index)) {
                    _cancellation.ThrowIfCancellationRequested();
                    uint pointer = IndexRowId(entry);
                    if (!live.TryGetValue(pointer, out int key) || !indexed.Add(pointer))
                        throw new InvalidDataException("A retained native index repeats a row or refers outside its live table records.");
                    if (isPrimary && !MatchesIntegerPrimaryKey(entry, key))
                        throw new InvalidDataException("A native primary index key disagrees with its live row value.");
                }
                if (isPrimary && indexed.Count != live.Count)
                    throw new InvalidDataException("The native primary index omits live table records.");
            }
        }

        private void RepairUpdatedRowFreeMap(AccessNativeDatabase database, AccessNativeTable table, HashSet<int> changedPages) {
            var existing = new HashSet<int>(database.OwnedPages(table.FreePages, _cancellation));
            if (!changedPages.Any(page => existing.Contains(page) !=
                (AccessNativeBinary.U16(_pages[page], 12) < 255 && AccessNativeBinary.U16(_pages[page], 2) > 2))) return;

            _mutationRowPages.Add(table, changedPages.ToList());
            UpdateMutationTableMaps(database, table);
            WriteMutationGlobalMaps(database);
        }
    }
}
