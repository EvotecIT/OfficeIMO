using System.IO.Compression;
using System.Text;
using OfficeIMO.BrowserData;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;
using OfficeIMO.Email.Tests;
using OfficeIMO.LegacyImport.Tests;
using OfficeIMO.Tests;

namespace OfficeIMO.Fuzzing;

/// <summary>
/// Seeds for formats that have no checked-in fixtures. MSG, TNEF, PST, Zimbra and mbox seeds are written by OfficeIMO's own
/// writers from the repository's EML fixtures; EPUB seeds are minimal hand-assembled packages.
/// </summary>
internal static class SeedGenerator {
    /// <summary>Repository root, set by the <c>corpus</c> command before generators run.</summary>
    public static string RepositoryRoot { get; set; } = Directory.GetCurrentDirectory();

    private const int MaxSourceMessages = 12;

    public static IEnumerable<(string Name, byte[] Data)> Msg() => Written(EmailFileFormat.OutlookMsg, ".msg");

    public static IEnumerable<(string Name, byte[] Data)> Tnef() => Written(EmailFileFormat.Tnef, ".tnef");

    private static IEnumerable<(string Name, byte[] Data)> Written(EmailFileFormat format, string extension) {
        var options = new EmailSaveOptions { Format = format };
        foreach ((string name, EmailDocument document) in SourceMessages()) {
            byte[]? data = TryWrite(() => document.ToBytes(options));
            if (data is not null) yield return (Path.ChangeExtension(name, extension), data);
        }
    }

    public static IEnumerable<(string Name, byte[] Data)> Pst() {
        List<(string Name, EmailDocument Document)> messages = SourceMessages().ToList();
        if (messages.Count == 0) yield break;
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-fuzz-seed-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            for (int take = 1; take <= 3; take++) {
                string path = Path.Combine(directory, "seed-" + take + ".pst");
                byte[]? data = TryWrite(() => {
                    using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path, new EmailStorePstWriterOptions())) {
                        EmailStoreFolderId folder = writer.AddFolder("Inbox");
                        foreach ((_, EmailDocument document) in messages.Take(take == 3 ? messages.Count : take)) {
                            writer.AddItem(folder, document);
                        }
                        writer.Complete();
                    }
                    return File.ReadAllBytes(path);
                });
                if (data is not null) yield return ("seed-" + take + ".pst", data);
            }
        } finally {
            try { Directory.Delete(directory, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }

    /// <summary>Notes databases from the builder of the email tests.</summary>
    public static IEnumerable<(string Name, byte[] Data)> Nsf() {
        yield return ("meeting.nsf", NsfSampleDatabases.CreateRepeatingMeeting().ToArray());
        yield return ("names.nsf", NsfSampleDatabases.CreateAddressBook().ToArray());
    }

    /// <summary>Plain TAR archives, because changes to a gzip stream rarely reach the code behind it.</summary>
    public static IEnumerable<(string Name, byte[] Data)> Zimbra() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-fuzz-seed-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            foreach ((string name, byte[] mailbox) in Mbox()) {
                string source = Path.Combine(directory, name);
                string target = Path.ChangeExtension(source, ".tgz");
                byte[]? data = TryWrite(() => {
                    File.WriteAllBytes(source, mailbox);
                    using (EmailStore store = EmailStore.Open(source)) store.SaveAsZimbraArchive(target);
                    using var input = new GZipStream(File.OpenRead(target), CompressionMode.Decompress);
                    using var output = new MemoryStream();
                    input.CopyTo(output);
                    return output.ToArray();
                });
                if (data is not null) yield return (Path.ChangeExtension(name, ".tar"), data);
            }
        } finally {
            try { Directory.Delete(directory, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }

    public static IEnumerable<(string Name, byte[] Data)> Mbox() {
        var builder = new MemoryStream();
        int index = 0;
        foreach (string path in EmlFixtures()) {
            byte[] message = File.ReadAllBytes(path);
            byte[] separator = Encoding.ASCII.GetBytes("From sender@example.invalid Thu Jan  1 00:00:00 2026\n");
            builder.Write(separator, 0, separator.Length);
            builder.Write(message, 0, message.Length);
            builder.WriteByte((byte)'\n');
            index++;
            if (index is 1 or 4) yield return ("seed-" + index + ".mbox", builder.ToArray());
        }
        if (index > 0) yield return ("seed-all.mbox", builder.ToArray());
    }

    /// <summary>The bookmark files of the tests, and each of them saved as HTML. By extension they would be lost among other files.</summary>
    public static IEnumerable<(string Name, byte[] Data)> Bookmarks() {
        string fixtures = Path.Combine(RepositoryRoot, "Sources", "OfficeIMO.BrowserData.Tests", "Fixtures");
        foreach (string path in Directory.EnumerateFiles(fixtures).Order(StringComparer.Ordinal)) {
            byte[] data = File.ReadAllBytes(path);
            yield return (Path.GetFileName(path), data);
            byte[]? html = TryWrite(() => BrowserBookmarks.Load(new MemoryStream(data)).ToBytes(new BrowserBookmarksSaveOptions { Format = BrowserBookmarkFormat.NetscapeHtml }));
            if (html is not null) yield return (Path.ChangeExtension(path, ".html"), html);
        }
    }

    public static IEnumerable<(string Name, byte[] Data)> Epub() {
        yield return ("minimal-3.epub", BuildEpub(epub3: true));
        yield return ("minimal-2.epub", BuildEpub(epub3: false));
    }

    public static IEnumerable<(string Name, byte[] Data)> OldWordProcessors() => [
        ("works.wps", LegacyFixtureFactory.WorksWord()),
        ("write.wri", LegacyFixtureFactory.Write(write: true)),
        ("ami-pro.sam", LegacyFixtureFactory.AmiPro()),
        ("wordstar.ws", LegacyFixtureFactory.WordStar()),
        ("wordstar-styles.ws", LegacyFixtureFactory.WordStarWithStyles()),
        ("word-pro.lwp", LegacyFixtureFactory.WordPro()),
    ];

    /// <summary>A HEIC picture made of a two-by-two grid. The tiles hold no real HEVC data.</summary>
    public static IEnumerable<(string Name, byte[] Data)> HeifGrid() => [
        ("grid.heic", HeicTestFixture.Create([
            new HeicTestFixture.Item("grid", 6, 4, HeicTestFixture.Grid(2, 2, 6, 4), HeicTestFixture.Rotation(1)),
            HeicTestFixture.Tile(1), HeicTestFixture.Tile(2), HeicTestFixture.Tile(3), HeicTestFixture.Tile(4),
        ], ("dimg", 1, [2, 3, 4, 5]))),
    ];

    /// <summary>One EMF and one WMF that select objects and draw shapes, text and a bitmap.</summary>
    public static IEnumerable<(string Name, byte[] Data)> Metafiles() {
        byte[][] emf = [
            Emf(17, 8), Emf(9, 1000, 1000), Emf(11, 100, 100), Emf(39, 1, 0, 0x0000FF, 0), Emf(37, 1), Emf(38, 2, 0, 3, 0, 0xFF),
            Emf(37, 2), Emf(43, 100, 200, 500, 600), Emf(42, 10, 10, 90, 90), Emf(33), Emf(35, 0x3F800000, 0, 0, 0x3F800000, 5, 5),
            Emf(59), Emf(27, 10, 10), Emf(54, 90, 90), Emf(61), Emf(60), Emf(62, 0, 0, 100, 100), Emf(34, -1),
            Emf(3, 0, 0, 100, 100, 3, 0, 0, 100, 0, 50, 90), Emf(8, 0, 0, 100, 100, 2, 6, 3, 3, 0, 0, 9, 0, 9, 9, 20, 20, 30, 20, 30, 30),
            Emf(86, 0, 0, 100, 100, 3, 0, 100, 0x00320032),
            Emf(84, 0, 0, 100, 100, 1, 0x3F800000, 0x3F800000, 10, 20, 2, 76, 0, 0, 0, 100, 100, 80, 0x00420041, 6, 6),
            Emf(81, 0, 0, 10, 10, 0, 0, 0, 0, 2, 2, 80, 40, 120, 16, 0, 0x00CC0020, 10, 10, 40, 2, 2, 0x00180001, 0, 16, 0, 0, 0, 0, 255, 0, 65280, 0),
            Emf(14, 0, 16, 20),
        ];
        var header = new int[27];
        header[0] = 1; header[1] = 108; header[4] = 100; header[5] = 100; header[8] = 2646; header[9] = 2646;
        header[10] = 0x464D4520; header[11] = 0x10000; header[12] = 108 + emf.Sum(record => record.Length); header[13] = emf.Length + 1; header[14] = 3;
        header[18] = 1000; header[19] = 1000; header[20] = 265; header[21] = 265;
        yield return ("shapes.emf", [.. Bytes(header), .. emf.SelectMany(record => record)]);

        byte[][] wmf = [
            Wmf(0x020B, 0, 0), Wmf(0x020C, 200, 400), Wmf(0x02FC, 0, 0xFF00, 0, 0), Wmf(0x012D, 0), Wmf(0x02FA, 0, 1, 0, 0xFF, 0), Wmf(0x012D, 1),
            Wmf(0x0324, 3, 0, 0, 400, 0, 200, 200), Wmf(0x0538, 1, 3, 0, 0, 9, 0, 9, 9), Wmf(0x041B, 90, 90, 10, 10), Wmf(0x0418, 90, 90, 10, 10),
            Wmf(0x0521, 2, 0x4241, 50, 50), Wmf(0x0A32, 60, 60, 2, 0, 0x4443),
            Wmf(0x0F43, 0x20, 0xCC, 0, 2, 2, 0, 0, 40, 40, 10, 10, 40, 0, 2, 0, 2, 0, 1, 24, 0, 0, 16, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 0, 0, 0, 0, 0, 0, 0),
            Wmf(0x01F0, 0), Wmf(0),
        ];
        int words = 9 + wmf.Sum(record => record.Length) / 2;
        yield return ("shapes.wmf", [.. Words(1, 9, 0x300, words & 0xFFFF, words >> 16, 4, wmf.Max(record => record.Length) / 2, 0, 0), .. wmf.SelectMany(record => record)]);
    }

    private static byte[] Emf(int type, params int[] values) => Bytes([type, 8 + values.Length * 4, .. values]);

    private static byte[] Wmf(int function, params int[] words) => Words([3 + words.Length, 0, function, .. words]);

    private static byte[] Bytes(int[] values) => values.SelectMany(BitConverter.GetBytes).ToArray();

    private static byte[] Words(params int[] values) => values.SelectMany(value => BitConverter.GetBytes((ushort)value)).ToArray();

    private static byte[] BuildEpub(bool epub3) {
        var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            ZipArchiveEntry mimetype = zip.CreateEntry("mimetype", CompressionLevel.NoCompression);
            using (var writer = new StreamWriter(mimetype.Open(), new UTF8Encoding(false))) writer.Write("application/epub+zip");
            Add(zip, "META-INF/container.xml",
                "<?xml version=\"1.0\"?><container version=\"1.0\" xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\">"
                + "<rootfiles><rootfile full-path=\"OEBPS/content.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>");
            string nav = epub3
                ? "<item id=\"nav\" href=\"nav.xhtml\" media-type=\"application/xhtml+xml\" properties=\"nav\"/>"
                : "<item id=\"ncx\" href=\"toc.ncx\" media-type=\"application/x-dtbncx+xml\"/>";
            Add(zip, "OEBPS/content.opf",
                "<?xml version=\"1.0\"?><package xmlns=\"http://www.idpf.org/2007/opf\" version=\"" + (epub3 ? "3.0" : "2.0")
                + "\" unique-identifier=\"id\"><metadata xmlns:dc=\"http://purl.org/dc/elements/1.1/\">"
                + "<dc:identifier id=\"id\">urn:uuid:00000000-0000-4000-8000-000000000001</dc:identifier>"
                + "<dc:title>Seed</dc:title><dc:language>en</dc:language>"
                + (epub3 ? "<meta property=\"dcterms:modified\">2026-01-01T00:00:00Z</meta>" : string.Empty)
                + "</metadata><manifest>" + nav
                + "<item id=\"c1\" href=\"c1.xhtml\" media-type=\"application/xhtml+xml\"/>"
                + "<item id=\"css\" href=\"style.css\" media-type=\"text/css\"/></manifest>"
                + "<spine" + (epub3 ? string.Empty : " toc=\"ncx\"") + "><itemref idref=\"c1\"/></spine></package>");
            if (epub3) {
                Add(zip, "OEBPS/nav.xhtml",
                    "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\" xmlns:epub=\"http://www.idpf.org/2007/ops\">"
                    + "<head><title>Nav</title></head><body><nav epub:type=\"toc\"><ol><li><a href=\"c1.xhtml\">One</a></li></ol></nav></body></html>");
            } else {
                Add(zip, "OEBPS/toc.ncx",
                    "<?xml version=\"1.0\"?><ncx xmlns=\"http://www.daisy.org/z3986/2005/ncx/\" version=\"2005-1\"><head/>"
                    + "<docTitle><text>Seed</text></docTitle><navMap><navPoint id=\"p1\" playOrder=\"1\"><navLabel><text>One</text></navLabel>"
                    + "<content src=\"c1.xhtml\"/></navPoint></navMap></ncx>");
            }
            Add(zip, "OEBPS/c1.xhtml",
                "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>One</title>"
                + "<link rel=\"stylesheet\" href=\"style.css\"/></head><body><h1>Chapter</h1><p>Text <em>with</em> <a href=\"#x\">link</a>.</p>"
                + "<table><tr><td>1</td></tr></table></body></html>");
            Add(zip, "OEBPS/style.css", "body{font-family:serif} h1{font-size:2em}");
        }
        return output.ToArray();
    }

    private static void Add(ZipArchive zip, string name, string content) {
        ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Optimal);
        using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    public static IEnumerable<(string Name, byte[] Data)> AsciiDoc() {
        yield return ("document.adoc", Encoding.UTF8.GetBytes("""
            = Document title
            :toc:

            == Section

            Text with *bold*, _italic_, `code`, footnote:[A note] and https://example.org[a link].

            * Item
            ** Nested item
            . Numbered

            [cols="1,2",options="header"]
            |===
            |Name |Value
            |A 2+|Spans
            |===

            [source,csharp]
            ----
            int value = 1;
            ----

            NOTE: An admonition.

            image::missing.png[Alternative text,100,50]
            """));
    }

    public static IEnumerable<(string Name, byte[] Data)> Mhtml() {
        yield return ("page.mht", Encoding.UTF8.GetBytes("""
            MIME-Version: 1.0
            Content-Type: multipart/related; boundary="part"; type="text/html"

            --part
            Content-Type: text/html; charset="utf-8"
            Content-Transfer-Encoding: quoted-printable
            Content-Location: http://example.org/index.html

            <html><head><link rel=3D"stylesheet" href=3D"style.css"></head><body><h1>Title</h1>=
            <table border=3D"1"><tr><td colspan=3D"2">A</td></tr><tr><td>B</td><td>C</td></tr></table>=
            <img src=3D"cid:pixel" width=3D"20" height=3D"20"></body></html>
            --part
            Content-Type: text/css
            Content-Location: http://example.org/style.css

            h1 { font-size: 20px; margin: 4px } td { padding: 3px; border: 1px solid #333 }
            --part
            Content-Type: image/gif
            Content-Transfer-Encoding: base64
            Content-ID: <pixel>

            R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7
            --part--
            """.ReplaceLineEndings("\r\n")));
    }

    private static IEnumerable<string> EmlFixtures() =>
        Directory.EnumerateFiles(Path.Combine(RepositoryRoot, "Sources"), "*.eml", SearchOption.AllDirectories)
            .Where(path => new FileInfo(path).Length <= 64 * 1024)
            .OrderBy(path => path, StringComparer.Ordinal)
            .Take(MaxSourceMessages);

    private static IEnumerable<(string Name, EmailDocument Document)> SourceMessages() {
        foreach (string path in EmlFixtures()) {
            EmailDocument? document = null;
            try {
                document = EmailDocument.Load(File.ReadAllBytes(path));
            } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
                // Intentionally malformed fixtures are not useful as structured seeds.
            }
            if (document is not null) yield return (Path.GetFileName(path), document);
        }
    }

    private static byte[]? TryWrite(Func<byte[]> write) {
        try {
            return write();
        } catch (Exception exception) when (ContractExceptions.IsExpected(exception) || exception is NotSupportedException) {
            return null;
        }
    }
}
