using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal static AccessNativeWriter StartTableEdit(AccessNativeDatabase database, long maximumBytes, CancellationToken cancellation) {
            if (!database.CanDecode(out _)) throw new NotSupportedException("Native edits require an unprotected database.");
            return CopySnapshot(database, maximumBytes, cancellation);
        }

        internal static int ValidateUserTable(AccessNativeDatabase database, AccessNativeTable table) {
            if (database.Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Indexed changes and insertions require Jet 4 or ACE 12.");
            AccessNativeIndex primary = ScalarUpdatePrimaryIndex(database, table);
            RequireWritableFields(table);

            AccessNativeColumn[] autoNumbers = table.Columns.Where(column => (column.Flags & 0x44) != 0).ToArray();
            if (autoNumbers.Length > 0) {
                var definition = database.Page(table.DefinitionPage, 2);
                if (autoNumbers.Length != 1 || autoNumbers[0] != primary.Columns[0] || (autoNumbers[0].Flags & 0x44) != 4
                    || I32(definition, 24) != 1 || I32(definition, 20) < 0)
                    throw new NotSupportedException("Native user row editing requires a nonnegative sequential Int32 AutoNumber counter with increment one.");
            }

            return table.Columns.IndexOf(primary.Columns[0]);
        }

        internal static void RequireWritableFields(AccessNativeTable table) {
            foreach (AccessNativeColumn column in table.Columns) {
                bool supported = column.Type switch {
                    1 or 2 => !column.Variable && column.Size == 1,
                    3 => !column.Variable && column.Size == 2,
                    4 or 6 => !column.Variable && column.Size == 4,
                    5 or 7 or 8 => !column.Variable && column.Size == 8,
                    10 => column.Variable && column.Size is >= 2 and <= 510 && (column.Size & 1) == 0,
                    11 or 12 => column.Variable,
                    15 => !column.Variable && column.Size == 16,
                    16 => !column.Variable && column.Size == 17 && column.Precision is > 0 and <= 28 && column.Scale <= column.Precision,
                    _ => false
                };
                if (!supported || column.Calculated || (column.Flags & 0xc0) != 0)
                    throw new NotSupportedException($"Field '{column.Name}' has an unsupported native layout for native row encoding.");
            }
        }

        internal void EditUserRows(AccessNativeDatabase database, AccessNativeTable table, IReadOnlyList<object?[]> additions,
            ISet<uint> removals, IReadOnlyDictionary<uint, object?[]> updates) {
            MutateRows(database, table, additions, removals, database.MaxRows, editedRows: updates, limitName: nameof(AccessLoadOptions.MaxRows));
        }

        private (int Page, int Slot, byte[] Bytes, int Growth, uint Root) BuildUserRowReplacement(AccessNativeDatabase database, uint pointer,
            Column[] columns, object?[] values) {
            int page = checked((int)(pointer >> 8)), slot = (int)(pointer & 255);
            var current = database.Row(page, slot, true, _cancellation, out uint body);
            page = checked((int)(body >> 8));
            slot = (int)(body & 255);
            if (body != pointer && (AccessNativeBinary.U16(database.Page(page, 1), 14 + slot * 2) & 0x8000) == 0)
                throw new InvalidDataException("A forwarded row points to a visible record.");
            if (AccessNativeBinary.U16(current, 0) != columns.Length)
                throw new NotSupportedException("The edited native record does not contain the current field layout.");
            if (values.Length != columns.Length) throw new ArgumentException("Native row values disagree with their schema.", nameof(values));

            byte[] replacement = Row(columns, values);
            if (replacement.Length > 4060) throw new NotSupportedException("The edited native row exceeds its qualified page capacity.");
            return (page, slot, replacement, replacement.Length - current.Length, pointer);
        }
    }
}
