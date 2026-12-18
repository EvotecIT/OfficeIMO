using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Reader;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderChunkHashTests {
    [Fact]
    public void ChunkHashIsSha256OfTheLengthFramedUtf8Input() {
        // Surrogate pairs land on every offset, so some straddle the hasher's internal buffer boundaries.
        var text = new StringBuilder();
        for (int index = 0; index < 3000; index++) text.Append(index % 3 == 0 ? "\U0001F600" : "zé");
        var chunk = new ReaderChunk {
            Kind = ReaderInputKind.Markdown,
            SourceId = "src:test",
            Text = text.ToString(),
            Markdown = "# Título",
            Location = new ReaderLocation { Path = "notes.md", PageNumber = 12, LogicalOrder = -42 }
        };

        string[] fields = {
            chunk.Kind.ToString(), "src:test", "notes.md", "", "", "", "", "", "", "12", "", "", "", "",
            chunk.Text, chunk.Markdown, ""
        };
        var expected = new StringBuilder("officeimo.reader.chunk.v2:");
        foreach (string field in fields) expected.Append(field.Length.ToString(CultureInfo.InvariantCulture)).Append(':').Append(field);
        expected.Append("16:logicalOrder:-42");
        byte[] digest;
        using (var sha256 = SHA256.Create()) digest = sha256.ComputeHash(Encoding.UTF8.GetBytes(expected.ToString()));
        var expectedHash = new StringBuilder(digest.Length * 2);
        foreach (byte value in digest) expectedHash.Append(value.ToString("x2", CultureInfo.InvariantCulture));

        Assert.Equal(expectedHash.ToString(), DocumentReaderEngine.ComputeChunkHash(chunk));
    }
}
