using System.Text;

namespace OfficeIMO.Mhtml.Tests;

public sealed class ArchiveTests {
    [Fact]
    public void AnArchiveWithAResourceThatHasNoIdentifierIsReportedAsDamaged() {
        const string archive = "MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=\"b\"; type=\"text/html\"\r\n\r\n" +
            "--b\r\nContent-Type: text/html\r\n\r\n<p>Page</p>\r\n--b\r\nContent-Type: image/gif\r\n\r\nGIF\r\n--b--\r\n";

        Assert.Throws<OfficeInvalidFileException>(() => MhtmlDocument.Load(new MemoryStream(Encoding.ASCII.GetBytes(archive))));
    }

    [Fact]
    public void SnapshotResolvesEncodedIdAndRelativeLocationAgainstSelectedRoot() {
        const string snapshot = """
            MIME-Version: 1.0
            Content-Type: multipart/related; boundary="field";
             type="text/html"; start="<report>"
            Snapshot-Content-Location: https://example.org/log/

            --field
            Content-Type: image/gif
            Content-ID: <map@example.org>
            Content-Location: ../images/map.gif
            Content-Transfer-Encoding: base64

            R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==
            --field
            Content-Type: text/html; charset=utf-8
            Content-Location: day/index.html
            Content-ID: <report>
            Content-Transfer-Encoding: quoted-printable

            <p>Caf=C3=A9</p><img src=3D"cid:map%40example.org">
            <img src=3D"../images/map.gif">
            <img src=3D"cid:missing%40example.org">
            --field--

            """;
        using var stream = new MemoryStream(Encoding.ASCII.GetBytes(snapshot.Replace("\r", "").Replace("\n", "\r\n")));
        var archive = MhtmlDocument.Load(stream);
        Assert.Contains("Café", archive.Html);
        Assert.Equal(new Uri("https://example.org/log/day/index.html"), archive.BaseUri);
        string embedded = archive.CreateEmbeddedImageDocumentResult().Value.HtmlForConversion;
        Assert.Contains("data:image/gif;base64,R0lGODlh", embedded);
        Assert.Contains("https://example.org/log/images/map.gif", archive.HtmlDocument.HtmlForConversion);
        Assert.DoesNotContain("map.gif", embedded);
        Assert.Contains("cid:map", archive.HtmlDocument.HtmlForConversion);
        Assert.DoesNotContain("cid:missing", archive.HtmlDocument.HtmlForConversion);
    }
}
