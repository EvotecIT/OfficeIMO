using System.Text;
using Xunit;

namespace OfficeIMO.Toml.Tests;

public class TomlBoundedInputTests {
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
