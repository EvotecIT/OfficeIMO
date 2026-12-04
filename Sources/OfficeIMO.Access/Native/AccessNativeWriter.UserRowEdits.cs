using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        /// <summary>Stages offline edits to a qualified user table while retaining the other source pages.</summary>
        internal static AccessNativeWriter BuildUserRowEdits(AccessNativeDatabase database, AccessNativeTable table,
            IReadOnlyList<object?[]> additions, ISet<uint> removals, IReadOnlyDictionary<uint, object?[]> updates,
            long maximumBytes, CancellationToken cancellation) {
            if (database.Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) || !database.CanDecode(out _))
                throw new NotSupportedException("Native user row editing requires an unprotected Jet 4 or ACE 12 source.");
            if (table.Indexes.Count != 1) throw new NotSupportedException("Native user row editing requires one Int32 primary index.");
            AccessNativeIndex primary = table.Indexes[0];
            if (primary.Type != 1 || primary.Columns.Length != 1 || primary.Columns[0].Type != 4 || primary.Columns[0].Variable
                || primary.Descending.Any(value => value) || primary.Flags != 0x89)
                throw new NotSupportedException("Native user row editing requires one ascending, required and unique Int32 primary index.");
            if (table.Columns.Any(column => column.Type switch {
                4 => column.Variable || column.Size != 4,
                10 => !column.Variable || column.Size < 2 || column.Size > 510 || (column.Size & 1) != 0,
                _ => true
            }))
                throw new NotSupportedException("Native user row editing requires qualified fixed Int32 and variable Short Text field layouts.");

            AccessNativeColumn[] autoNumbers = table.Columns.Where(column => (column.Flags & 0x44) != 0).ToArray();
            if (autoNumbers.Length > 0) {
                var definition = database.Page(table.DefinitionPage, 2);
                if (autoNumbers.Length != 1 || autoNumbers[0] != primary.Columns[0] || (autoNumbers[0].Flags & 0x44) != 4
                    || I32(definition, 24) != 1 || I32(definition, 20) < 0)
                    throw new NotSupportedException("Native user row editing requires a nonnegative sequential Int32 AutoNumber counter with increment one.");
            }

            AccessNativeWriter writer = CopySnapshot(database, maximumBytes, cancellation);
            using (database.PreserveMutationMetadataAllowance()) {
                writer.MutateRows(database, table, additions, removals, database.MaxRows, editedRows: updates);
            }
            return writer;
        }

        private (int Page, int Slot, byte[] Bytes, int Growth) BuildUserRowReplacement(AccessNativeDatabase database, uint pointer,
            Column[] columns, object?[] values) {
            int page = checked((int)(pointer >> 8)), slot = (int)(pointer & 255);
            if ((AccessNativeBinary.U16(database.Page(page, 1), 14 + slot * 2) & 0x4000) != 0)
                throw new NotSupportedException("Native user row updates require direct records.");
            var current = database.Row(page, slot, false, _cancellation);
            if (AccessNativeBinary.U16(current, 0) != columns.Length)
                throw new NotSupportedException("The edited native record does not contain the current field layout.");
            if (values.Length != columns.Length) throw new ArgumentException("Native row values disagree with their schema.", nameof(values));

            byte[] replacement = Row(columns, values);
            if (replacement.Length > 4060) throw new NotSupportedException("The edited native row exceeds its qualified page capacity.");
            return (page, slot, replacement, replacement.Length - current.Length);
        }
    }
}
