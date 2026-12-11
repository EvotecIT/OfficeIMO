using System.Text;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private static byte[] PropertyText(string text) {
            if (text.StartsWith("\uFEFF", StringComparison.Ordinal))
                throw new NotSupportedException("A native property cannot start with a text compression marker.");
            return AccessNativeBinary.Unicode.GetBytes(text);
        }

        private static byte[]? Properties(IReadOnlyDictionary<string, object?> properties) {
            if (properties.Count == 0) return null;
            string[] names = properties.Keys.ToArray();
            return PropertyMaps(names, new[] { (Name: "", Type: (ushort)0, Values: properties.Select(p => (Index: Array.IndexOf(names, p.Key), Type: (byte)10, Payload: PropertyText((string)p.Value!))).ToArray()) });
        }
        private static byte[]? ColumnProperties(Table table) {
            var maps = new List<(string Name, ushort Type, (int Index, byte Type, byte[] Payload)[] Values)>();
            foreach (var column in table.Columns) {
                var values = new List<(int, byte, byte[])>();
                if (column.Type is 10 or 12 && column.AllowZeroLength) values.Add((0, 1, new byte[] { byte.MaxValue }));
                if (column.Required) values.Add((1, 1, new byte[] { byte.MaxValue }));
                if (values.Count != 0) maps.Add((column.Name, 1, values.ToArray()));
            }
            return maps.Count == 0 ? null : PropertyMaps(new[] { "AllowZeroLength", "Required" }, maps.ToArray());
        }
        private static byte[] PropertyMaps(string[] names, (string Name, ushort Type, (int Index, byte Type, byte[] Payload)[] Values)[] maps) {
            using MemoryStream result = new MemoryStream(); using BinaryWriter writer = new BinaryWriter(result, AccessNativeBinary.Unicode, true);
            writer.Write(new byte[] { (byte)'M', (byte)'R', (byte)'2', 0 });
            using (MemoryStream block = new MemoryStream()) {
                using BinaryWriter nameWriter = new BinaryWriter(block, AccessNativeBinary.Unicode, true);
                foreach (string name in names) { byte[] bytes = AccessNativeBinary.Unicode.GetBytes(name); nameWriter.Write((ushort)bytes.Length); nameWriter.Write(bytes); }
                WritePropertyChunk(writer, 128, block.ToArray());
            }
            foreach ((string Name, ushort Type, (int Index, byte Type, byte[] Payload)[] Values) map in maps) {
                using MemoryStream block = new MemoryStream(); using BinaryWriter valueWriter = new BinaryWriter(block, AccessNativeBinary.Unicode, true);
                byte[] name = PropertyText(map.Name); valueWriter.Write(6 + name.Length); valueWriter.Write((ushort)name.Length); valueWriter.Write(name);
                foreach ((int Index, byte Type, byte[] Payload) value in map.Values) {
                    valueWriter.Write(checked((ushort)(8 + value.Payload.Length)));
                    // A field rule without the DDL flag is visible through DAO but is not enforced.
                    valueWriter.Write((byte)(map.Type == 1 && value.Type == 1 ? 1 : 0));
                    valueWriter.Write(value.Type);
                    valueWriter.Write((ushort)value.Index); valueWriter.Write((ushort)value.Payload.Length); valueWriter.Write(value.Payload);
                }
                WritePropertyChunk(writer, map.Type, block.ToArray());
            }
            return result.ToArray();
        }
        private static void WritePropertyChunk(BinaryWriter writer, ushort type, byte[] block) { writer.Write(block.Length + 6); writer.Write(type); writer.Write(block); }
    }
}
