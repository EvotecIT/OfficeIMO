using System.Text;
namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private byte[] DefinitionBody(Table table) {
            using MemoryStream content = new MemoryStream(); using BinaryWriter writer = new BinaryWriter(content, AccessNativeBinary.Unicode, true);
            // Access updates the application store with ordinary table and field permissions.
            bool system = table.Name.StartsWith("MSys", StringComparison.Ordinal) &&
                table.Name is not ("MSysAccessStorage" or "MSysResources" or "MSysComplexType_Attachment");
            writer.Write(0); writer.Write(1625); writer.Write(table.Rows.Length); writer.Write(table.AutoNumberLast); writer.Write(1);
            writer.Write(0); writer.Write(0L); writer.Write((byte)(system && table.Name != "MSysComplexColumns" ? 0x53 : 0x4e));
            writer.Write((short)table.Columns.Length); writer.Write((short)table.Columns.Count(c => c.Variable)); writer.Write((short)table.Columns.Length);
            Index[] physicalIndexes = PhysicalIndexes(table);
            writer.Write(table.Indexes.Count); writer.Write(physicalIndexes.Length); writer.Write(table.MapPointers[0]); writer.Write(table.MapPointers[1]);
            foreach (Index index in physicalIndexes) { writer.Write(0); writer.Write(index.UniqueCount); writer.Write(0); }
            List<(Column Column, int Number, int Variable, int Fixed)> blocks = new List<(Column Column, int Number, int Variable, int Fixed)>();
            int variable = 0, fixedOffset = 0;
            for (int i = 0; i < table.Columns.Length; i++) {
                Column column = table.Columns[i];
                blocks.Add((column, i, variable, fixedOffset));
                if (column.Variable) variable++; else if (column.Type != 1) fixedOffset += column.Size;
            }
            foreach (var block in blocks)
                WriteColumnDefinition(writer, block.Column, block.Number, block.Variable, block.Fixed, system);
            foreach ((Column Column, int Number, int Variable, int Fixed) block in blocks) { byte[] name = AccessNativeBinary.Unicode.GetBytes(block.Column.Name); writer.Write((short)name.Length); writer.Write(name); }
            for (int i = 0; i < physicalIndexes.Length; i++) {
                WritePhysicalIndex(writer, physicalIndexes[i], table.MapPointers[i + 2]);
            }
            foreach ((Index index, int i) indexed in table.Indexes.Select((index, i) => (index, i)).OrderBy(x => x.index.Name, StringComparer.OrdinalIgnoreCase)) {
                Index index = indexed.index; int physical = Array.FindIndex(physicalIndexes, candidate => candidate.RootPage == index.RootPage);
                WriteLogicalIndex(writer, index, indexed.i, physical);
            }
            foreach (Index index in table.Indexes.OrderBy(x => x.Name, StringComparer.OrdinalIgnoreCase)) { byte[] name = AccessNativeBinary.Unicode.GetBytes(index.Name); writer.Write((short)name.Length); writer.Write(name); }
            int longMapRow = 2 + physicalIndexes.Length;
            for (int i = 0; i < table.Columns.Length; i++) {
                if (table.Columns[i].Type != 11 && table.Columns[i].Type != 12) continue;
                writer.Write((short)i); writer.Write(table.MapPointers[longMapRow++]); writer.Write(table.MapPointers[longMapRow++]);
            }
            writer.Write((short)-1); writer.Flush();
            // The declared definition length includes the page header; its free-space accounting reserves a further eight bytes.
            byte[] body = content.ToArray(); U32(body, 0, (uint)(body.Length + 8));
            return body;
        }
        private static void WritePhysicalIndex(BinaryWriter writer, Index index, uint map) {
            writer.Write(1923);
            for (int j = 0; j < 10; j++) { writer.Write((short)(j < index.Columns.Length ? index.Columns[j] : -1)); writer.Write((byte)(j < index.Columns.Length ? 1 : 0)); }
            writer.Write(map); writer.Write(index.RootPage); writer.Write(0); writer.Write(index.Flags); writer.Write((byte)0); writer.Write(0);
        }

        private static void WriteLogicalIndex(BinaryWriter writer, Index index, int number, int physical) {
            writer.Write(1625); writer.Write(number); writer.Write(physical); writer.Write(index.RelatedType); writer.Write(index.RelatedIndex); writer.Write(index.RelatedTable);
            writer.Write((index.Cascade & AccessCascades.Update) != 0);
            writer.Write((index.Cascade & AccessCascades.Delete) != 0);
            writer.Write(index.Type); writer.Write(0);
        }

        private static void WriteColumnDefinition(BinaryWriter writer, Column column, int number, int variable, int fixedOffset, bool system) {
            writer.Write(column.Type); writer.Write(1625); writer.Write((short)number);
            writer.Write((short)variable); writer.Write((short)number);
            writer.Write(column.Type == 18 ? column.ComplexId : column.Type == 16 ? column.Precision | (column.Scale << 8) : column.Type == 10 || column.Type == 12 ? 1033 : 0);
            byte flags = (byte)(column.Variable ? 2 : 3);
            if (column.IsSystemSid) flags |= 0x30;
            if (system) flags |= 0x10;
            if (column.AutoNumber) flags |= 4;
            writer.Write(flags); writer.Write(column.ExtraFlags); writer.Write(0);
            writer.Write((short)(column.Variable || column.Type == 1 ? 0 : fixedOffset)); writer.Write((short)column.Size);
        }

        private void WriteDefinition(Table table) => WriteDefinition(table.DefinitionPage, DefinitionBody(table));

        private void WriteDefinition(int pageNumber, byte[] body) {
            int offset = 0;
            while (offset < body.Length) {
                _cancellation.ThrowIfCancellationRequested();
                byte[] page = _pages[pageNumber]; Array.Clear(page, 0, page.Length); page[0] = 2; page[1] = 1;
                int count = Math.Min(PageSize - 8, body.Length - offset);
                Buffer.BlockCopy(body, offset, page, 8, count); offset += count;
                U16(page, 2, (ushort)Math.Max(0, PageSize - 16 - count));
                if (offset < body.Length) { int next = Allocate(); U32(page, 4, (uint)next); pageNumber = next; }
            }
        }
    }
}
