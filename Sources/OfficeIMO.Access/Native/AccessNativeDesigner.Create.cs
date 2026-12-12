using System.Text;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        internal static (byte[] Blob, byte[] TypeInfo) Create(bool report, AccessDesign layout, bool compact) {
            var unicode = new UnicodeEncoding(false, false, true);
            using var blob = new MemoryStream();
            using var writer = new BinaryWriter(blob, unicode, true);
            void Property(int id, short code, int type, int defaultWidth, byte[] value) {
                if (compact) {
                    WriteCompactProperty(writer, id, value);
                    return;
                }
                writer.Write(id);
                writer.Write(code);
                writer.Write(type);
                writer.Write(defaultWidth);
                writer.Write(value.Length);
                writer.Write(value);
            }
            void Marker(byte value) {
                if (compact) writer.Write(value);
                else writer.Write((int)value);
            }
            writer.Write((short)(compact ? 19 : 21));
            writer.Write((short)(compact ? 19 : 20));
            writer.Write(0);
            writer.Write((short)(report ? 151 : 150));
            Property(99, 150, 3, 4, BitConverter.GetBytes(checked((short)layout.Width)));
            Property(208, 376, 9, 0, Guid.NewGuid().ToByteArray());
            if (layout.Source != null) Property(220, 156, 12, 4, unicode.GetBytes(layout.Source.Name));
            Property(221, 17, 12, 4, unicode.GetBytes(layout.Caption));
            if (layout.GroupField != null) {
                Marker(255);
                writer.Write((ushort)3);
                writer.Write((short)159); // Group level
                Property(1, 175, 1, 1, Array.Empty<byte>());
                Property(220, 27, 12, 4, unicode.GetBytes(layout.GroupField.Name));
                Marker(253);
                writer.Write((short)157); // Group header
                Property(0, 75, 1, 1, Array.Empty<byte>());
                Property(96, 44, 3, 4, BitConverter.GetBytes((short)layout.GroupHeight));
                Property(223, 20, 10, 4, unicode.GetBytes("GroupHeader0"));
                Property(231, 376, 9, 0, Guid.NewGuid().ToByteArray());
                Controls(AccessSection.GroupHeader);
            } else Marker(254);
            writer.Write((short)152);
            Property(96, 44, 3, 4, BitConverter.GetBytes(checked((short)layout.DetailHeight)));
            Property(223, 20, 10, 4, unicode.GetBytes("Detail"));
            Property(231, 376, 9, 0, Guid.NewGuid().ToByteArray());
            Controls(AccessSection.Detail);
            void Controls(AccessSection section) {
                var controls = layout.Controls.Where(c => c.Section == section).ToArray();
                if (controls.Length == 0) {
                    Marker(253);
                    return;
                }
                Marker(255);
                writer.Write((ushort)controls.Length);
                foreach (var control in controls) {
                    writer.Write(control.Kind);
                    Property(96, 54, 3, 4, BitConverter.GetBytes((short)control.Left));
                    Property(97, 141, 3, 4, BitConverter.GetBytes((short)control.Top));
                    Property(98, 150, 3, 4, BitConverter.GetBytes((short)control.Width));
                    Property(99, 44, 3, 4, BitConverter.GetBytes((short)control.Height));
                    Property(220, 20, 10, 4, unicode.GetBytes(control.Name));
                    if (control.Field != null) Property(221, 27, 12, 4, unicode.GetBytes(control.Field.Name));
                    else Property(221, 17, 12, 4, unicode.GetBytes(control.Caption!));
                    Property(control.Kind switch { 100 => 234, 104 => 245, 109 => 250, _ => throw new InvalidDataException() },
                        376, 9, 0, Guid.NewGuid().ToByteArray());
                    Marker(253);
                }
            }
            writer.Flush();

            using var info = new MemoryStream();
            using var types = new BinaryWriter(info, Encoding.ASCII, true);
            types.Write(0xaccdeaf7u);
            types.Write(report ? 407 : 150);
            types.Write(-1);
            types.Write((layout.GroupField == null ? 1 : 2) + layout.Controls.Count + (layout.Source?.Columns.Count ?? 0));
            types.Write(Guid.NewGuid().ToByteArray());
            types.Write((byte)152);
            types.Write((byte)(report ? 25 : 24));
            types.Write((short)0);
            types.Write(0);
            types.Write(Encoding.ASCII.GetBytes("Detail\0\0"));
            int ordinal = 0;
            foreach (var control in layout.Controls) {
                types.Write((byte)control.Kind);
                types.Write((byte)(report ? 27 : control.Kind switch { 100 => 13, 104 => 11, 109 => 18, _ => throw new InvalidDataException() }));
                types.Write((short)0);
                types.Write(++ordinal);
                types.Write(Encoding.ASCII.GetBytes(control.Name));
                types.Write((byte)0);
                types.Write((byte)0);
            }
            if (layout.Source != null) foreach (var column in layout.Source.Columns) {
                types.Write((byte)255);
                types.Write((byte)30);
                types.Write((short)0);
                types.Write(++ordinal);
                types.Write(Encoding.ASCII.GetBytes(column.Name + "\0\0"));
            }
            if (layout.GroupField != null) {
                types.Write((byte)157);
                types.Write((byte)25);
                types.Write((short)0);
                types.Write(++ordinal);
                types.Write(Encoding.ASCII.GetBytes("GroupHeader0\0\0"));
            }
            types.Flush();
            return (blob.ToArray(), info.ToArray());
        }
    }
}
