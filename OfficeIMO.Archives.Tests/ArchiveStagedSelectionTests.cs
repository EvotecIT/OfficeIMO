namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveStagedSelectionTests {
    [Fact]
    public void DiskBackedSolidSelectionRetainsRequestedOrderAndOutlivesInspection() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZip", "solid-lzma2.7z");
        ArchiveReadBatch result;
        using (ArchiveInspection inspection = ArchiveInspector.Open(path)) {
            int first = inspection.Entries.Single(entry => entry.RawName == "notes/café.txt").Ordinal;
            int second = inspection.Entries.Single(entry => entry.RawName == "notes/second.txt").Ordinal;
            int empty = inspection.Entries.Single(entry => entry.RawName == "notes/empty.txt").Ordinal;
            int[] selected = { second, empty, first };
            ArchiveReadPlan plan = inspection.PlanRead(selected);
            Assert.Equal(1, plan.SevenZipFolderCount);
            result = inspection.ReadMembersToTemporaryStorage(selected, plan.SelectedBytes);
            Assert.Equal(selected, result.Members.Select(member => member.Entry.Ordinal));
            Assert.Equal(plan.SelectedBytes, result.SelectedBytes);
            Assert.Equal(plan.DecodedBytes, result.DecodedBytes);
        }

        using ArchiveReadBatch batch = result;
        Assert.All(batch.Members, member => { Assert.True(member.Content.CanRead); Assert.False(member.Content.CanWrite); });
        Assert.Equal(0, batch.Members[1].Content.Length);
        Assert.Equal(string.Concat(Enumerable.Repeat("Harbour lights, chapter ten.\n", 800)), Read(batch.Members[0].Content));
        Assert.Equal(string.Concat(Enumerable.Repeat("Harbour lights, chapter two.\n", 800)), Read(batch.Members[2].Content));
        Assert.Equal(-1, batch.Members[0].Content.ReadByte());
        Stream saved = batch.Members[2].Content;
        batch.Dispose();
        Assert.Empty(batch.Members);
        Assert.Throws<ObjectDisposedException>(() => saved.ReadByte());
    }

    [Fact]
    public void DiskBackedCabinetSelectionRejectsAnOversizedSpoolBeforeAnyDecoding() {
        byte[] source = ArchiveFixtures.StoredCab(("one", Encoding.UTF8.GetBytes("abc")), ("two", Encoding.UTF8.GetBytes("defg")));
        int[] ordinals = { 1, 0 };
        using var tooSmall = ArchiveInspector.Open(new MemoryStream(source), new ArchiveInspectionOptions { MaxTemporaryBytes = 6 });
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => tooSmall.ReadMembersToTemporaryStorage(ordinals, 7));
        Assert.Equal(nameof(ArchiveInspectionOptions.MaxTemporaryBytes), error.LimitName);
        Assert.Equal(0, tooSmall.ReadBytes);

        using var inspection = ArchiveInspector.Open(new MemoryStream(source), new ArchiveInspectionOptions { MaxTemporaryBytes = 7 });
        using ArchiveReadBatch batch = inspection.ReadMembersToTemporaryStorage(ordinals, 7);
        Assert.Equal(7, batch.DecodedBytes);
        Assert.Equal("defg", Read(batch.Members[0].Content));
        Assert.Equal("abc", Read(batch.Members[1].Content));
    }

    private static string Read(Stream source) {
        using var reader = new StreamReader(source, Encoding.UTF8, true, 1024, leaveOpen: true);
        return reader.ReadToEnd();
    }
}
