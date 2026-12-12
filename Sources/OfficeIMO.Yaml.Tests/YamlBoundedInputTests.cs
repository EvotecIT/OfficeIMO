using System.Text;
using Xunit;

namespace OfficeIMO.Yaml.Tests;

public class YamlBoundedInputTests {
    [Fact]
    public void EarlyWalkAndLateDocumentEditPreserveSiblingContentAndPaths() {
        using var document = YamlDocument.Parse("---\n[a, b, c]\n---\nname: old # keep\n");
        var first = document.Documents[0].Root;
        Assert.Equal("a", first.Descendants().Skip(1).First().AsString());
        var value = (YamlScalar)document.Documents[1].Root.Select("name")!;
        Assert.Same(value, document.Select(value.GetPath()));
        value.Value("new");
        Assert.Equal("---\n[a, b, c]\n---\nname: new # keep\n", document.ToString());
        Assert.Equal(new[] { "a", "b", "c" }, first.Descendants().Skip(1).Select(n => n.AsString()));
    }

    [Fact]
    public void DetachedCollectionsSurviveTheOriginalDocument() {
        using var target = YamlDocument.Create();
        using (var original = YamlDocument.Parse("outer: {items: [1, 2]}")) {
            var subtree = original.Select("outer")!;
            Assert.True(original.Remove("outer"));
            target.Root = subtree;
        }
        using var copy = YamlDocument.Parse(target.ToString());
        Assert.Equal("2", copy.Select("items[1]")!.AsString());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ByteLimitConsumesOnlyOneProbeByteAndAcceptsExactLength(bool asynchronous) {
        const string input = "a: 1";
        var options = new YamlLoadOptions { MaxInputBytes = input.Length };
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(input + new string(' ', 1000)));
        if (asynchronous) {
            await Assert.ThrowsAsync<YamlLimitExceededException>(() => YamlDocument.LoadAsync(source, options));
        } else {
            Assert.Throws<YamlLimitExceededException>(() => YamlDocument.Load(source, options));
        }
        Assert.Equal(input.Length + 1L, source.Position);

        using var exact = new MemoryStream(Encoding.UTF8.GetBytes(input));
        using var document = asynchronous ? await YamlDocument.LoadAsync(exact, options) : YamlDocument.Load(exact, options);
        Assert.Equal(input, document.ToString());
    }
}
