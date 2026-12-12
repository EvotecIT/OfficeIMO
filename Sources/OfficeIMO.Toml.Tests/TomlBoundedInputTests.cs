using System.Text;
using Xunit;

namespace OfficeIMO.Toml.Tests;

public class TomlBoundedInputTests {
    [Fact]
    public void Utf8SliceOwnsDecodedTextAndCountsTheBomAgainstTheByteLimit() {
        var bytes = Encoding.UTF8.GetBytes("\uFEFFname = 'Łódź'\r\n");
        var packet = new byte[bytes.Length + 2];
        packet[0] = packet[packet.Length - 1] = 0xff;
        bytes.CopyTo(packet, 1);
        var input = new ReadOnlyMemory<byte>(packet, 1, bytes.Length);
        Assert.Throws<TomlLimitExceededException>(() => TomlDocument.ParseUtf8(input, new TomlLoadOptions { MaxInputBytes = bytes.Length - 1 }));
        using var document = TomlDocument.ParseUtf8(input, new TomlLoadOptions { MaxInputBytes = bytes.Length });
        Array.Clear(packet, 0, packet.Length);
        Assert.Equal("Łódź", Assert.IsType<TomlValue>(document.Select("name")).Value);
        using var saved = new MemoryStream();
        document.Save(saved);
        Assert.Equal(bytes, saved.ToArray());
    }

    [Fact]
    public void NestedDottedKeysKeepTheirOwnPathsWhenReusingArrayDepths() {
        const string text = "[[group]]\na.b = [{ x.y = 1 }, { x.y = 2 }]\n\"\" = { z = 3 }\n[[group]]\na.b = [{ x.y = 4 }]\n";
        using var doc = TomlDocument.Parse(text);
        Assert.Equal(2L, Assert.IsType<TomlValue>(doc.Select("group[0].a.b[1].x.y")).Value);
        Assert.Equal(4L, Assert.IsType<TomlValue>(doc.Select("group[1].a.b[0].x.y")).Value);
        Assert.Equal(text, doc.ToString());
    }

    [Theory]
    [InlineData(1)]
    [InlineData(4)]
    public void PullReaderBoundsEncodingProbeAndRefills(int limit) {
        var options = new TomlReaderOptions { MaxInputBytes = limit };
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("\uFEFF\U0001F600 = 1"));
        Assert.Throws<TomlLimitExceededException>(() => {
            using var reader = new TomlReader(stream, options);
            while (reader.Read()) { }
        });
        Assert.Equal(limit + 1L, stream.Position);

        using var text = new StringReader("   # trailing");
        Assert.Throws<TomlLimitExceededException>(() => {
            using var reader = new TomlReader(text, options);
            while (reader.Read()) { }
        });
        Assert.Equal("   # trailing".Substring(limit + 1), text.ReadToEnd());
    }

    [Fact]
    public void SerializerStopsAtFirstExcessCharacter() {
        using var reader = new StringReader("a = 1  # trailing");
        var options = new TomlSerializerOptions { ReaderOptions = new TomlReaderOptions { MaxInputBytes = 5 } };
        Assert.Throws<TomlLimitExceededException>(() => TomlSerializer.Deserialize<Dictionary<string, int>>(reader, options));
        Assert.Equal(" # trailing", reader.ReadToEnd());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ByteLimitConsumesOnlyOneProbeByteAndAcceptsExactLength(bool asynchronous) {
        const string input = "a = 1";
        var options = new TomlLoadOptions { MaxInputBytes = input.Length };
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(input + new string(' ', 1000)));
        if (asynchronous) {
            await Assert.ThrowsAsync<TomlLimitExceededException>(() => TomlDocument.LoadAsync(source, options));
        } else {
            Assert.Throws<TomlLimitExceededException>(() => TomlDocument.Load(source, options));
        }
        Assert.Equal(input.Length + 1L, source.Position);

        using var exact = new MemoryStream(Encoding.UTF8.GetBytes(input));
        using var document = asynchronous ? await TomlDocument.LoadAsync(exact, options) : TomlDocument.Load(exact, options);
        Assert.Equal(input, document.ToString());
    }
}
