using OfficeIMO.Archives;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Archives;
using OfficeIMO.Reader.AsciiDoc;
using OfficeIMO.Word;
using System.IO.Compression;
using System.Text;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>A part that cannot be read, a wrong file name or a syntax error costs at most that part, never the text around it.</summary>
public sealed class ReaderDamagedPartsTests {
    private static readonly OfficeDocumentReader All = ReaderTestReaders.All;

    [Theory]
    [InlineData("mail.eml")]
    [InlineData("box.mbox")]
    [InlineData("pack.zip")]
    public async Task ANestedDocumentOverItsOwnLimitLeavesTheRestReadable(string name) {
        var limited = new ReaderAsciiDocOptions();
        limited.LoadOptions.MaxInputCharacters = 8;
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers()
            .AddAsciiDocHandler(limited, replaceExisting: true).Build();
        byte[] tooLong = Encoding.UTF8.GetBytes("A paragraph beyond the limit.");
        byte[] source = name == "pack.zip"
            ? Zip(("a.adoc", tooLong), ("b.txt", Encoding.UTF8.GetBytes("Kept words")))
            : Encoding.ASCII.GetBytes((name == "box.mbox" ? "From ann@example.com Tue Dec 29 10:00:00 2026\n" : "") + Message("a.adoc", tooLong));

        Assert.Equal("MaxInputCharacters", Assert.Throws<OfficeLimitExceededException>(() => reader.ReadDocument(tooLong, "a.adoc")).LimitName);
        foreach (OfficeDocumentReadResult result in new[] { reader.ReadDocument(source, name), await reader.ReadDocumentAsync(source, name) }) {
            Assert.Contains("Kept words", result.GetText());
            Assert.Contains("MaxInputCharacters", string.Join("\n", result.Diagnostics.Select(diagnostic => diagnostic.Message)));
        }
        Assert.Contains(reader.Enumerate(source, name), chunk => chunk.Text.Contains("Kept words"));
    }

    [Fact]
    public void TemplatesThatAreNotYetYamlKeepTheirText() {
        const string template = "{{- if .Values.enabled }}\nname: {{ .Release.Name }}-web\n{{- end }}\n";
        OfficeDocumentReadResult result = All.ReadDocument(Encoding.UTF8.GetBytes(template), "web.yaml");
        Assert.Contains(template, result.Chunks.Select(chunk => chunk.Text));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "parse-failed");
    }

    [Theory]
    [InlineData("offer.doc", "{\\rtf1\\ansi Mislabeled words}", ReaderInputKind.Rtf)]
    [InlineData("offer.docx", "{\\rtf1\\ansi Mislabeled words}", ReaderInputKind.Rtf)]
    [InlineData("page.doc", "<html><body><p>Mislabeled words</p></body></html>", ReaderInputKind.Html)]
    [InlineData("report.xls", "<html><body><table><tr><td>Mislabeled words</td></tr></table></body></html>", ReaderInputKind.Html)]
    [InlineData("archive.doc", "MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=\"b\"\r\n\r\n--b\r\nContent-Location: file:///C:/a.htm\r\nContent-Type: text/html; charset=\"utf-8\"\r\n\r\n<html><body><p>Mislabeled words</p></body></html>\r\n--b--\r\n", ReaderInputKind.Html)]
    [InlineData("letter.doc", "Mislabeled words in a plain letter.", ReaderInputKind.Text)]
    [InlineData("export.xls", "Name\tCity\nMislabeled words\tOslo\n", ReaderInputKind.Csv)]
    public async Task TextNamedLikeAnOfficeFileIsReadAsWhatItIs(string name, string content, ReaderInputKind expected) {
        byte[] bytes = Encoding.UTF8.GetBytes(content);
        foreach (OfficeDocumentReadResult result in new[] { All.ReadDocument(bytes, name), await All.ReadDocumentAsync(bytes, name) }) {
            Assert.Equal(expected, result.Kind);
            Assert.Contains("Mislabeled words", result.GetText());
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "input-kind-mismatch");
        }
        Assert.Contains(All.Enumerate(bytes, name), chunk => chunk.Text.Contains("Mislabeled words"));
        Assert.Contains("Mislabeled words", All.ReadDocument(Encoding.ASCII.GetBytes(Message(name, bytes)), "mail.eml").GetText());
    }

    [Fact]
    public void BytesThatAreNeitherAnOfficeFileNorTextStayRefused() {
        byte[] noise = Enumerable.Range(0, 4096).Select(index => (byte)(index * 73 >> 3)).ToArray();
        foreach (string name in new[] { "broken.doc", "broken.xls", "broken.docx" })
            Assert.ThrowsAny<Exception>(() => All.ReadDocument(noise, name));
        // A package without Word content is damaged, not an archive to unpack.
        Assert.ThrowsAny<Exception>(() => All.ReadDocument(Zip(("notes.txt", Encoding.UTF8.GetBytes("text"))), "broken.docx"));
    }

    [Fact]
    public void ConcealedTextOfAnAttachedPageNamedLikeAWordFileIsReported() {
        byte[] page = Encoding.UTF8.GetBytes("<html><body><p>Visible words</p><p style=\"display:none\">Concealed words</p></body></html>");
        string asPage = All.ReadDocument(Encoding.ASCII.GetBytes(Message("page.html", page)), "mail.eml").GetText();
        string asWord = All.ReadDocument(Encoding.ASCII.GetBytes(Message("page.doc", page)), "mail.eml").GetText();
        Assert.Contains("Visible words", asWord);
        Assert.Equal(asPage.Contains("Concealed words"), asWord.Contains("Concealed words"));
    }

    [Fact]
    public void ArchiveMembersWithoutAKnownExtensionAreReadByTheirContent() {
        using var word = new MemoryStream();
        using (WordDocument document = WordDocument.Create(word)) {
            document.AddParagraph("Word words");
            document.Save();
        }
        byte[] program = Enumerable.Range(0, 4096).Select(index => (byte)(index * 73 >> 3)).ToArray();
        byte[] zip = Zip(("README", Encoding.UTF8.GetBytes("Readme words")), ("upload.part", word.ToArray()), ("tool.bin", program),
            ("installer", Encoding.UTF8.GetBytes(string.Join("\n", Enumerable.Range(10_000, 15_000)) + "\0\u0001payload")));

        OfficeDocumentReadResult rich = All.ReadDocument(zip, "pack.zip");
        Assert.Contains("Readme words", rich.GetText());
        Assert.Contains("Word words", rich.GetText());
        Assert.Contains(rich.Diagnostics, diagnostic => diagnostic.Location?.Path == "pack.zip::tool.bin");
        Assert.Contains(rich.Diagnostics, diagnostic => diagnostic.Location?.Path == "pack.zip::installer");
        Assert.DoesNotContain("payload", rich.GetText());

        ReaderChunk[] chunks = All.Enumerate(zip, "pack.zip").ToArray();
        Assert.Contains(chunks, chunk => chunk.Text.Contains("Readme words"));
        // A read that returns only chunks has no other place to say what it left out.
        string warning = Assert.Single(chunks.SelectMany(chunk => chunk.Warnings ?? Array.Empty<string>()));
        Assert.Contains("2 archive entries", warning);
        Assert.Contains("pack.zip::installer", warning);
    }

    [Theory]
    [InlineData(null, ReaderErrorCodes.PasswordRequired)]
    [InlineData("wrong", ReaderErrorCodes.InvalidPassword)]
    public void AnArchiveWithEncryptedNamesAsksForItsPassword(string? password, string expected) {
        using var archive = new MemoryStream();
        TestArchives.Write(ArchiveFormat.SevenZip, archive, new[] { ArchiveWriteEntry.File("notes.txt", Encoding.UTF8.GetBytes("Secret words")) },
            new SevenZipArchiveWriterOptions { Password = "fictional", EncryptHeader = true });
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(new ReaderArchiveOptions { Password = password }).Build();
        Exception error = Assert.ThrowsAny<Exception>(() => reader.ReadDocument(archive.ToArray(), "notes.7z"));
        Assert.Equal(expected, reader.ClassifyReadError(error, "notes.7z"));
    }

    private static string Message(string attachmentName, byte[] attachment) =>
        "MIME-Version: 1.0\nFrom: ann@example.com\nTo: bob@example.com\nSubject: Test\nContent-Type: multipart/mixed; boundary=parts\n\n"
        + "--parts\nContent-Type: text/plain\n\nKept words\n--parts\nContent-Type: application/octet-stream\n"
        + "Content-Disposition: attachment; filename=" + attachmentName + "\nContent-Transfer-Encoding: base64\n\n"
        + Convert.ToBase64String(attachment) + "\n--parts--\n";

    private static byte[] Zip(params (string Name, byte[] Bytes)[] entries) {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach ((string name, byte[] bytes) in entries) {
                using Stream output = archive.CreateEntry(name).Open();
                output.Write(bytes, 0, bytes.Length);
            }
        }
        return stream.ToArray();
    }
}
