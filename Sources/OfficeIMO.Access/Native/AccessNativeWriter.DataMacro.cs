namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal static AccessNativeWriter BuildDataMacro(AccessNativeDatabase database, int tableId, byte[]? expected,
            byte[]? payload, long maximumBytes) {
            var catalog = database.Definition(2, "MSysObjects", default);
            int id = catalog.Columns.FindIndex(c => c.Name == "Id");
            int extra = catalog.Columns.FindIndex(c => c.Name == "LvExtra");
            if (id < 0 || extra < 0 || catalog.Columns[extra].Type != 11 || !database.CanDecode(out _))
                throw new NotSupportedException("The catalog has no qualified table data-macro storage.");
            using var cursor = new AccessNativeRowCursor(catalog, default, rowLimit: database.MaxCatalogObjects);
            var replacements = new Dictionary<uint, byte[]>();
            while (cursor.Read(default)) {
                if (!Equals(cursor.GetValue(id, default), tableId)) continue;
                var stored = (byte[]?)cursor.GetValue(extra, default);
                if (stored == null ? expected != null : expected == null || !stored.SequenceEqual(expected))
                    throw new NotSupportedException("The stored macro map contains other or unqualified properties.");
                replacements.Add(cursor.CurrentPointer, payload ?? Array.Empty<byte>());
            }
            if (replacements.Count != 1) throw new InvalidDataException("A table must have exactly one native catalog entry.");
            var writer = CopySnapshot(database, maximumBytes, default);
            writer.ReplaceBinaryValues(catalog, catalog.Columns[extra], replacements, payload == null ? BinaryEdit.Clear : BinaryEdit.Set);
            return writer;
        }
    }
}
