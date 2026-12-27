using System.Text;
using OfficeIMO.Archives;
using OfficeIMO.Archives.Tests;

namespace OfficeIMO.Fuzzing;

/// <summary>Seeds for <see cref="ArchiveTargets"/>, made by the builders of the archive tests or by the archive writers.</summary>
internal static class ArchiveSeeds {
    private static string Fixtures => Path.Combine(SeedGenerator.RepositoryRoot, "Sources", "OfficeIMO.Archives.Tests", "Fixtures");

    public static IEnumerable<(string Name, byte[] Data)> Msi() => [
        ("plain.msi", ArchiveFixtures.Msi()),
        ("wide.msi", ArchiveFixtures.Msi(wideMedia: true, longStrings: true)),
        ("two-cabinets.msi", ArchiveFixtures.Msi(twoCabinets: true)),
        ("many-cabinets.msi", ArchiveFixtures.Msi(cabinetCount: 5)),
        ("aliases.msi", ArchiveFixtures.MsiAliasFiles(false, new MsiFixtureFile("one"), new MsiFixtureFile("two", "world"))),
        ("metadata.msi", ArchiveFixtures.MsiMetadataOnly()),
    ];

    public static IEnumerable<(string Name, byte[] Data)> Rpm() => [
        ("gzip.rpm", new RpmFixture().Build()),
        ("stripped.rpm", new RpmFixture { Stripped = true }.Build()),
        ("source.rpm", new RpmFixture { Source = true }.Build()),
        // Without compression and digests a changed payload still reaches the reader of its directory.
        ("stored.rpm", new RpmFixture { WithoutDigests = true, Compressor = null, Compress = static data => data }.Build()),
        ("stored-stripped.rpm", new RpmFixture { WithoutDigests = true, Stripped = true, Compressor = null, Compress = static data => data }.Build()),
        ("zstd.rpm", new RpmFixture { Compressor = "zstd", Compress = static data => RpmFixture.Pack(data, ArchiveCompression.Zstandard) }.Build()),
        ("xz.rpm", new RpmFixture { Compressor = "xz", Compress = static data => RpmFixture.Pack(data, ArchiveCompression.Xz) }.Build()),
    ];

    /// <summary>Packages whose control and data archives are stored, so a change is not lost in a compressed stream.</summary>
    public static IEnumerable<(string Name, byte[] Data)> Deb() {
        const string control = "Package: sample\nVersion: 1.2-3\nArchitecture: amd64\nMaintainer: Someone <someone@example.org>\nInstalled-Size: 12\n"
            + "Depends: libc6 (>= 2.14), other | another\nDescription: a sample\n Longer text.\n .\n Last line.\n";
        byte[] controlTar = Tar(("./control", control), ("./md5sums", "d41d8cd98f00b204e9800998ecf8427e  usr/share/sample/empty\n"),
            ("./postinst", "#!/bin/sh\nexit 0\n"), ("./conffiles", "/etc/sample.conf\n"));
        byte[] dataTar = Tar(("./etc/sample.conf", "key=value\n"), ("./usr/share/sample/empty", ""), ("./usr/share/sample/readme.txt", "Text\n"));
        yield return ("stored.deb", Archive(ArchiveFormat.Ar, ("debian-binary", "2.0\n"u8.ToArray()), ("control.tar", controlTar), ("data.tar", dataTar)));
        yield return ("gzip.deb", Archive(ArchiveFormat.Ar, ("debian-binary", "2.0\n"u8.ToArray()),
            ("control.tar.gz", RpmFixture.Pack(controlTar, ArchiveCompression.GZip)), ("data.tar.xz", RpmFixture.Pack(dataTar, ArchiveCompression.Xz))));
    }

    /// <summary>Whole archives, and the members of a table of contents that the target wraps itself.</summary>
    public static IEnumerable<(string Name, byte[] Data)> Xar() {
        byte[] text = Encoding.UTF8.GetBytes("Installed text\n");
        byte[] cpio = XarBuilder.Cpio(("./readme.txt", 1, 1, text), ("./alias.txt", 1, 1, text), ("TRAILER!!!", 0, 1, []));
        yield return ("plain.xar", new XarBuilder().File("a.txt", text).Folder("folder", inner => inner.File("b.txt", text, "application/x-gzip", XarBuilder.Zlib(text))).Build());
        foreach ((string name, byte[] payload) in new[] { ("cpio", cpio), ("pbzx", XarBuilder.Pbzx(cpio, 64)), ("gzip", RpmFixture.Pack(cpio, ArchiveCompression.GZip)) }) {
            yield return (name + ".pkg", new XarBuilder().File("PackageInfo", Encoding.UTF8.GetBytes("<pkg-info identifier=\"org.example\" version=\"1\" install-location=\"/\"/>"))
                .File("Payload", payload).Build());
        }
        yield return ("members.xml", Encoding.UTF8.GetBytes("<file id=\"7\"><name>b.txt</name><type>file</type><mode>0644</mode><uid>0</uid><user>root</user>"
            + "<mtime>2026-01-01T00:00:00Z</mtime><data><encoding style=\"application/octet-stream\"/><offset>32</offset><size>7</size><length>7</length></data></file>"));
        yield return ("links.xml", Encoding.UTF8.GetBytes("<file id=\"8\"><name>folder</name><type>directory</type><file id=\"9\"><name>link</name><type>symlink</type>"
            + "<link type=\"file\">../a.txt</link></file></file><file id=\"10\"><name enctype=\"base64\">Yy50eHQ=</name><type link=\"1\">hardlink</type></file>"));
        foreach (string path in Directory.EnumerateFiles(Path.Combine(Fixtures, "Xar")).Where(static path => Path.GetExtension(path) is ".xar" or ".pkg").Order(StringComparer.Ordinal)) {
            yield return (Path.GetFileName(path), File.ReadAllBytes(path));
        }
    }

    public static IEnumerable<(string Name, byte[] Data)> ZstandardDictionaries() {
        byte[][] samples = Enumerable.Range(0, 300).Select(static index => Encoding.UTF8.GetBytes("{\"id\":" + index + ",\"name\":\"record " + index % 13 + "\",\"value\":" + index * 7 + "}")).ToArray();
        yield return ("trained.dict", ZstandardDictionary.Train(samples, 2048).ToBytes());
    }

    public static IEnumerable<(string Name, byte[] Data)> CompressedTar() {
        foreach (string path in Directory.EnumerateFiles(Fixtures, "*.tar.*", SearchOption.AllDirectories).Order(StringComparer.Ordinal)) {
            if (new FileInfo(path).Length <= 64 * 1024) yield return (Path.GetFileName(path), File.ReadAllBytes(path));
        }
    }

    /// <summary>Volume sets from the fixtures, each packed as one input.</summary>
    public static IEnumerable<(string Name, byte[] Data)> Volumes() {
        string cabinets = Path.Combine(SeedGenerator.RepositoryRoot, "Build", "Archives", "CabinetSets", "evidence", "fixtures");
        IEnumerable<string> files = Directory.EnumerateFiles(Fixtures, "*", SearchOption.AllDirectories)
            .Concat(Directory.Exists(cabinets) ? Directory.EnumerateFiles(cabinets, "*.cab", SearchOption.AllDirectories) : []);
        foreach (IGrouping<string, string> set in files.GroupBy(static path => SetName(path) ?? string.Empty).OrderBy(static set => set.Key, StringComparer.Ordinal)) {
            string[] parts = set.OrderBy(VolumeOrder).ThenBy(static path => path, StringComparer.Ordinal).ToArray();
            if (set.Key.Length == 0 || parts.Length < 2 || parts.Sum(static path => new FileInfo(path).Length) > 128 * 1024) continue;
            yield return (Path.GetFileName(set.Key), FolderInput.Pack(parts.Select(static (path, index) => ("part" + index.ToString("D3"), File.ReadAllBytes(path)))));
        }
        byte[] content = new byte[150_000];
        new Random(4).NextBytes(content);
        var archive = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(archive, ArchiveFormat.SevenZip)) {
            writer.Add(ArchiveWriteEntry.File("noise.bin", content[..40_000]));
            writer.Complete();
        }
        yield return ("split.7z", FolderInput.Pack(archive.ToArray().Chunk(16_000).Select(static (part, index) => ("part" + index.ToString("D3"), part))));
    }

    private static string? SetName(string path) {
        string name = Path.GetFileNameWithoutExtension(path), extension = Path.GetExtension(path).ToLowerInvariant(), folder = Path.GetDirectoryName(path)!;
        int part = name.LastIndexOf("part", StringComparison.OrdinalIgnoreCase);
        if (extension is ".rar" or ".cab" && part >= 0 && name[(part + 4)..].All(char.IsAsciiDigit)) return Path.Combine(folder, name[..part] + extension);
        return extension is ".zip" or ".rar" || extension.Length == 4 && extension[1] is 'z' or 'r' && char.IsAsciiDigit(extension[2]) || int.TryParse(extension.TrimStart('.'), out _)
            ? Path.Combine(folder, name) : null;
    }

    // The ZIP file is the last volume of its set, the RAR file the first.
    private static int VolumeOrder(string path) => Path.GetExtension(path).ToLowerInvariant() switch { ".zip" => 1, ".rar" => -1, _ => 0 };

    /// <summary>Archives with links that point inside, outside and at each other.</summary>
    public static IEnumerable<(string Name, byte[] Data)> Links() {
        byte[] content = "content"u8.ToArray();
        foreach (ArchiveFormat format in new[] { ArchiveFormat.Tar, ArchiveFormat.Zip, ArchiveFormat.Cpio }) {
            var output = new MemoryStream();
            using (ArchiveWriter writer = ArchiveWriter.Create(output, format)) {
                writer.Add(ArchiveWriteEntry.Directory("folder"));
                writer.Add(ArchiveWriteEntry.File("folder/a.txt", content));
                writer.Add(ArchiveWriteEntry.SymbolicLink("folder/inside", "a.txt"));
                writer.Add(ArchiveWriteEntry.SymbolicLink("up", "folder/inside"));
                if (format == ArchiveFormat.Tar) writer.Add(ArchiveWriteEntry.HardLink("hard.txt", "folder/a.txt"));
                writer.Complete();
            }
            yield return ("links" + format, output.ToArray());
        }
    }

    public static IEnumerable<(string Name, byte[] Data)> Content() {
        byte[] text = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Range(0, 60).Select(static index => "line " + index * 37 % 101 + " of the text\n")));
        var noise = new byte[900];
        new Random(1).NextBytes(noise);
        for (int choice = 0; choice < 16; choice++) {
            foreach (byte[] body in new[] { text, noise, [.. text, .. noise, .. text], new byte[700], [] }) {
                yield return ("content", [(byte)choice, (byte)(choice / 3), (byte)(choice * 5), (byte)(choice * 40), .. body]);
            }
        }
    }

    private static byte[] Tar(params (string Name, string Text)[] files) =>
        Archive(ArchiveFormat.Tar, files.Select(static file => (file.Name.TrimStart('.', '/'), Encoding.UTF8.GetBytes(file.Text))).ToArray());

    private static byte[] Archive(ArchiveFormat format, params (string Name, byte[] Content)[] files) {
        var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, format)) {
            foreach ((string name, byte[] content) in files) writer.Add(ArchiveWriteEntry.File(name, content));
            writer.Complete();
        }
        return output.ToArray();
    }
}
