namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveEditorRewriteTests {
    [Theory]
    [InlineData("tar")]
    [InlineData("tar.xz")]
    [InlineData("tar.br")]
    [InlineData("7z")]
    public void TarAndSevenZipEditsKeepFormatContentTimesAndExecuteBits(string name) {
        ArchiveFormat format = name switch {
            "tar" => ArchiveFormat.Tar, "tar.xz" => ArchiveFormat.TarXz, "tar.br" => ArchiveFormat.TarBrotli, _ => ArchiveFormat.SevenZip
        };
        var time = new DateTimeOffset(2021, 3, 4, 5, 6, 8, TimeSpan.Zero);
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "edit." + name);
        TestArchives.Write(format, path, new[] {
            ArchiveWriteEntry.Directory("bin", time),
            ArchiveWriteEntry.File("bin/tool", Encoding.ASCII.GetBytes("#!/bin/sh\n"), time, unixMode: 0x1ED),
            ArchiveWriteEntry.File("old.txt", Encoding.ASCII.GetBytes("old"), time),
            ArchiveWriteEntry.File("drop.txt", Encoding.ASCII.GetBytes("drop"), time),
            ArchiveWriteEntry.File("swap.txt", Encoding.ASCII.GetBytes("before"), time)
        });

        ArchiveEditor.Update(path, edits => {
            Assert.Equal(new[] { "bin/", "bin/tool", "old.txt", "drop.txt", "swap.txt" }, edits.Names);
            edits.Rename(2, "new.txt");
            edits.Remove(3);
            edits.Replace(4, ArchiveWriteEntry.File("swap.txt", Encoding.ASCII.GetBytes("after"), time));
            edits.Add(ArchiveWriteEntry.File("added.txt", Encoding.ASCII.GetBytes("added"), time));
        });

        using ArchiveReader reader = ArchiveReader.Open(path);
        Assert.Equal(format, reader.Format);
        Assert.Equal(new[] { "bin", "bin/tool", "new.txt", "swap.txt", "added.txt" }, reader.Entries.Select(entry => entry.Path));
        ArchiveEntry tool = reader.Entries[1];
        Assert.Equal(time, tool.LastWriteTime);
        if (format.Container == ArchiveContainer.Tar) Assert.Equal(0x49, tool.UnixMode & 0x49);
        Assert.Equal("old", Read(reader, 2));
        Assert.Equal("after", Read(reader, 3));
        Assert.Equal("added", Read(reader, 4));
    }

    [Fact]
    public void TarEditsKeepFractionsOfASecond() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "edit.tar");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTar", "gnu-pax.tar"), path);
        DateTimeOffset?[] times;
        using (ArchiveReader before = ArchiveReader.Open(path)) times = before.Entries.Select(entry => entry.LastWriteTime).ToArray();
        Assert.Contains(times, time => time!.Value.Ticks % TimeSpan.TicksPerSecond != 0);

        ArchiveEditor.Update(path, edits => edits.Add(ArchiveWriteEntry.File("added.txt", new byte[] { 1 })));

        using ArchiveReader after = ArchiveReader.Open(path);
        Assert.Equal(times, after.Entries.Take(times.Length).Select(entry => entry.LastWriteTime));
    }

    [Fact]
    public void AnEditWithNoChangesLeavesTheFileUntouchedAndOtherFormatsAreRefused() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "same.tar");
        TestArchives.Write(ArchiveFormat.Tar, path, new[] { ArchiveWriteEntry.File("a.txt", new byte[] { 1 }) });
        DateTime written = File.GetLastWriteTimeUtc(path);
        ArchiveEditor.Update(path, _ => { });
        Assert.Equal(written, File.GetLastWriteTimeUtc(path));

        string cab = Path.Combine(fixture.Root, "files.cab");
        TestArchives.Write(ArchiveFormat.Cab, cab, new[] { ArchiveWriteEntry.File("a.txt", new byte[] { 1 }) });
        Assert.Throws<NotSupportedException>(() => ArchiveEditor.Update(cab, edits => edits.Remove(0)));
    }

    private static string Read(ArchiveReader reader, int ordinal) {
        using Stream member = reader.OpenRead(ordinal);
        using var text = new StreamReader(member);
        return text.ReadToEnd();
    }

    [Fact]
    public void EncryptedSevenZipIsRefusedRatherThanRewrittenWithoutEncryption() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "secret.7z");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipAes", "data-lzma.7z"), path);
        byte[] original = File.ReadAllBytes(path);

        Assert.Throws<NotSupportedException>(() => ArchiveEditor.Update(path, edits => edits.Rename(0, "renamed.bin"),
            readerOptions: new ArchiveReaderOptions { Password = "Orbit!Fixture" }));

        Assert.Equal(original, File.ReadAllBytes(path));
    }
}
