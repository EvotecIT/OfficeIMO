namespace OfficeIMO.OneNote.Tests;

public sealed class TocGlobalIdReaderTests {
    [Fact]
    public void CopiedRangeResolvesEachCompactIdThroughTheDeclaredDependency() {
        var objectSpace = new Guid("10000000-0000-0000-0000-000000000001");
        var revision = new Guid("10000000-0000-0000-0000-000000000002");
        var dependent = new Guid("10000000-0000-0000-0000-000000000003");
        var firstId = new Guid("10000000-0000-0000-0000-000000000004");
        var secondId = new Guid("10000000-0000-0000-0000-000000000005");

        var nodes = new[] {
            Inline(OneNoteFileNodeId.RevisionManifestListStart, writer => {
                WriteExtendedGuid(writer, objectSpace, 1);
                writer.Write(2U);
            }),
            Revision(revision, Guid.Empty),
            Inline(OneNoteFileNodeId.GlobalIdTableStart, writer => writer.Write((byte)0)),
            Entry(4, firstId),
            Entry(5, secondId),
            Inline(OneNoteFileNodeId.GlobalIdTableEnd),
            Inline(OneNoteFileNodeId.RevisionManifestEnd),
            Revision(dependent, revision),
            Inline(OneNoteFileNodeId.GlobalIdTableStart, writer => writer.Write((byte)0)),
            Inline(OneNoteFileNodeId.GlobalIdTableEntry3, writer => {
                writer.Write(4U);
                writer.Write(2U);
                writer.Write(10U);
            }),
            Inline(OneNoteFileNodeId.GlobalIdTableEnd),
            CompactRoot(10, 7, 1),
            CompactRoot(11, 9, 2),
            Inline(OneNoteFileNodeId.RevisionManifestEnd)
        };
        var manifestList = new OneNoteFileNodeList(1, Array.Empty<OneNoteFileNodeListFragment>(), nodes);
        OneNoteRevisionStoreObjectReadResult result = OneNoteRevisionStoreObjectReader.Read(Stream.Null, manifestList, 0, new OneNoteLoadOptions());

        Assert.Collection(result.Revisions[1].RootObjects,
            root => Assert.Equal(new OneNoteExtendedGuid(firstId, 7, 4), root.ObjectId),
            root => Assert.Equal(new OneNoteExtendedGuid(secondId, 9, 4), root.ObjectId));
    }

    private static OneNoteFileNode Revision(Guid id, Guid dependency) {
        return Inline(OneNoteFileNodeId.RevisionManifestStart4, writer => {
            WriteExtendedGuid(writer, id, 1);
            WriteExtendedGuid(writer, dependency, dependency == Guid.Empty ? 0U : 1U);
            writer.Write(0UL);
            writer.Write(1U);
            writer.Write((ushort)0);
        });
    }

    private static OneNoteFileNode Entry(uint index, Guid id) {
        return Inline(OneNoteFileNodeId.GlobalIdTableEntry, writer => {
            writer.Write(index);
            writer.Write(id.ToByteArray());
        });
    }

    private static OneNoteFileNode CompactRoot(uint index, byte value, uint role) {
        return Inline(OneNoteFileNodeId.RootObjectReference2, writer => {
            writer.Write((index << 8) | value);
            writer.Write(role);
        });
    }

    private static void WriteExtendedGuid(BinaryWriter writer, Guid id, uint value) {
        writer.Write(id.ToByteArray());
        writer.Write(value);
    }

    private static OneNoteFileNode Inline(OneNoteFileNodeId id, Action<BinaryWriter>? write = null) {
        using var buffer = new MemoryStream();
        using var writer = new BinaryWriter(buffer);
        write?.Invoke(writer);
        byte[] payload = buffer.ToArray();
        return new OneNoteFileNode((ushort)id, payload.Length + 4, 0, 0, OneNoteFileNodeBaseType.Inline, 0, null, payload);
    }
}
