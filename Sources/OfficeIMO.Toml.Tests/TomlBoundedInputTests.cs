using System.Text;
using Xunit;

namespace OfficeIMO.Toml.Tests;

public class TomlBoundedInputTests {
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
