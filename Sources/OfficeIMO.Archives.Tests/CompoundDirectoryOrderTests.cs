using System.Buffers.Binary;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Tests;

public sealed class CompoundDirectoryOrderTests {
    [Fact]
    public void DirectoryStoredAsASortedListIsRead() {
        // Some writers link every entry to the next one in place of building a balanced tree.
        const int count = 400;
        byte[] file = OfficeCompoundFileWriter.Write(Enumerable.Range(0, count)
            .Select(index => new OfficeCompoundStream("S" + index.ToString("000"), new[] { (byte)index })).ToArray());
        int directory = (BinaryPrimitives.ReadInt32LittleEndian(file.AsSpan(48)) + 1) * 512;
        int[] entries = Enumerable.Range(0, count)
            .Select(index => file.AsSpan().IndexOf(Encoding.Unicode.GetBytes("S" + index.ToString("000")))).ToArray();
        void Link(int entry, int field, int target) => BinaryPrimitives.WriteInt32LittleEndian(file.AsSpan(entry + field), target);
        Link(directory, 76, (entries[0] - directory) / 128);
        for (int i = 0; i < count; i++) {
            Link(entries[i], 68, -1);
            Link(entries[i], 72, i + 1 < count ? (entries[i + 1] - directory) / 128 : -1);
        }

        Assert.True(OfficeCompoundFileReader.TryRead(file, out Dictionary<string, byte[]> streams, out string? error), error);

        Assert.Equal(count, streams.Count);
        Assert.Equal(new[] { unchecked((byte)(count - 1)) }, streams["S399"]);
    }
}
