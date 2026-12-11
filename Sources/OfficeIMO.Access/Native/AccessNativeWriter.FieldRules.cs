using OfficeIMO.Drawing;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal void SetFieldRule(AccessNativeTable table, AccessColumn field, string rule, bool value) {
            if (rule == "Required" ? value : !value) {
                int ordinal = field.Table.Columns.Items.IndexOf(field);
                using var rows = new AccessNativeRowCursor(table, _cancellation);
                while (rows.Read(_cancellation)) {
                    if (rule == "Required" ? rows.IsNull(ordinal) : rows.GetValue(ordinal, _cancellation) is "")
                        throw new InvalidDataException($"Stored values in '{field.Name}' violate the requested {rule} rule.");
                }
            }

            var database = table.Database;
            var catalog = database.Definition(2, "MSysObjects", _cancellation);
            int id = catalog.Columns.FindIndex(c => c.Name == "Id");
            int propertyOrdinal = catalog.Columns.FindIndex(c => c.Name == "LvProp");
            if (id < 0 || propertyOrdinal < 0 || catalog.Columns[propertyOrdinal].Type != 11)
                throw new NotSupportedException("The catalog has no qualified field property storage.");
            using var cursor = new AccessNativeRowCursor(catalog, _cancellation, rowLimit: database.MaxCatalogObjects);
            var replacements = new Dictionary<uint, byte[]>();
            while (cursor.Read(_cancellation)) {
                if (!Equals(cursor.GetValue(id, _cancellation), table.DefinitionPage)) continue;
                byte[]? original = (byte[]?)cursor.GetValue(propertyOrdinal, _cancellation);
                replacements.Add(cursor.CurrentPointer, PatchFieldRule(original, field.Name, rule, value));
            }
            if (replacements.Count != 1) throw new InvalidDataException("A table must have exactly one native catalog entry.");
            ReplaceBinaryValues(catalog, catalog.Columns[propertyOrdinal], replacements, initialize: true);
        }

        // Rename only the selected map header or remove that map. Preserve other
        // records, including explicit false values and their native flag bytes.
        private static byte[]? ChangeFieldMap(byte[] bytes, string field, string? name) {
            var data = new OfficeByteView(bytes);
            if (I32(data, 0) != 0x32524d) throw new NotSupportedException("Unrecognized property directory.");
            for (int position = 4; position < bytes.Length;) {
                int size = I32(data, position);
                if (size < 6 || size > bytes.Length - position) throw new InvalidDataException("Invalid property map length.");
                if (size > 12 && AccessNativeBinary.U16(data, position + 4) == 1) {
                    int header = I32(data, position + 6);
                    int length = AccessNativeBinary.U16(data, position + 10);
                    if (header != length + 6 || header > size - 6)
                        throw new NotSupportedException("The field property map has an unqualified header.");
                    if (StringComparer.OrdinalIgnoreCase.Equals(Unicode.GetString(bytes, position + 12, length), field)) {
                        using var output = new MemoryStream();
                        using var writer = new BinaryWriter(output, Unicode, leaveOpen: true);
                        writer.Write(bytes, 0, position);
                        if (name != null) {
                            byte[] label = Unicode.GetBytes(name);
                            writer.Write(checked(size - length + label.Length));
                            writer.Write((ushort)1);
                            writer.Write(6 + label.Length);
                            writer.Write(checked((ushort)label.Length));
                            writer.Write(label);
                            writer.Write(bytes, position + 12 + length, size - 12 - length);
                        }
                        writer.Write(bytes, position + size, bytes.Length - position - size);
                        return output.ToArray();
                    }
                }
                position += size;
            }
            return null;
        }

        // Keep unknown records and property indices in place. Only extend the name
        // directory and the selected field map when a rule is absent.
        private static byte[] PatchFieldRule(byte[]? original, string field, string rule, bool value) {
            byte flag = value ? byte.MaxValue : (byte)0;
            if (original == null || original.Length == 0)
                return PropertyMaps(new[] { rule }, new[] { (field, (ushort)1, new[] { (0, (byte)1, new[] { flag }) }) });
            var data = new OfficeByteView(original);
            if (I32(data, 0) != 0x32524d || AccessNativeBinary.U16(data, 8) != 128)
                throw new NotSupportedException("Field edits require a native MR2 property directory.");
            int namesEnd = checked(4 + I32(data, 4));
            var names = new List<string>();
            for (int p = 10; p < namesEnd;) {
                int length = AccessNativeBinary.U16(data, p);
                names.Add(Unicode.GetString(original, p + 2, length));
                p += length + 2;
            }
            int target = names.FindIndex(name => StringComparer.OrdinalIgnoreCase.Equals(name, rule));
            bool addName = target < 0;
            if (addName) target = names.Count;
            int map = -1, end = -1, existing = -1;
            for (int start = namesEnd; start < original.Length;) {
                int size = I32(data, start), type = AccessNativeBinary.U16(data, start + 4);
                if (size < 6 || size > original.Length - start || type == 128)
                    throw new NotSupportedException("Expected a single property name directory.");
                if (type == 1 && size > 12 &&
                    StringComparer.OrdinalIgnoreCase.Equals(Unicode.GetString(original, start + 12, AccessNativeBinary.U16(data, start + 10)), field)) {
                    if (map >= 0) throw new InvalidDataException("Ambiguous native field property map.");
                    map = start;
                    end = start + size;
                    for (int p = checked(start + 6 + I32(data, start + 6)); p < end;) {
                        int record = AccessNativeBinary.U16(data, p);
                        if (record < 8 || record > end - p) throw new InvalidDataException("Invalid field property record.");
                        if (AccessNativeBinary.U16(data, p + 4) == target) {
                            if (record != 9 || data[p + 3] != 1 || AccessNativeBinary.U16(data, p + 6) != 1)
                                throw new NotSupportedException("The field rule has an unknown native encoding.");
                            existing = p + 8;
                        }
                        p += record;
                    }
                }
                start += size;
            }
            if (existing >= 0) {
                original[existing - 6] = 1; // DDL rule, enforced by the engine.
                original[existing] = flag;
                return original;
            }

            using var output = new MemoryStream();
            using var writer = new BinaryWriter(output, Unicode, leaveOpen: true);
            writer.Write(original, 0, namesEnd);
            if (addName) {
                byte[] name = Unicode.GetBytes(rule);
                writer.Write(checked((ushort)name.Length));
                writer.Write(name);
                U32(output.GetBuffer(), 4, (uint)(output.Length - 4));
            }
            if (map < 0) {
                writer.Write(original, namesEnd, original.Length - namesEnd);
                byte[] name = Unicode.GetBytes(field);
                writer.Write(6 + 6 + name.Length + 9);
                writer.Write((ushort)1);
                writer.Write(6 + name.Length);
                writer.Write(checked((ushort)name.Length));
                writer.Write(name);
            } else {
                writer.Write(original, namesEnd, map - namesEnd);
                writer.Write(end - map + 9);
                writer.Write(original, map + 4, end - map - 4);
            }
            writer.Write((ushort)9);
            writer.Write((byte)1); // DDL
            writer.Write((byte)1); // Boolean
            writer.Write(checked((ushort)target));
            writer.Write((ushort)1);
            writer.Write(flag);
            if (map >= 0) writer.Write(original, end, original.Length - end);
            return output.ToArray();
        }
    }
}
