using System.Text;
using Xunit;

namespace OfficeIMO.Yaml.Tests;

public class YamlBoundedInputTests {
    [Fact]
    public void TypedWalkPreservesComplexKeysAliasesAndEdits() {
        const string input = "skip: [a, b, c]\n? {key: first}\n: &target {value: {deep: 1}}\nref: *target\n";
        using var document = YamlDocument.Parse(input);
        var root = document.Documents[0].Root.AsMapping();
        var mappings = root.Descendants<YamlMapping>().ToArray();
        Assert.Equal(4, mappings.Length);
        Assert.Same(root, mappings[0]);
        Assert.Same(root[1].Key, mappings[1]);
        Assert.Same(root[1].Value, mappings[2]);
        Assert.Equal("1", mappings[3]["deep"]!.AsString());
        Assert.Same(root["ref"], Assert.Single(root.Descendants<YamlAlias>()));
        Assert.Equal(input, document.ToString());

        root.Remove("skip");
        var added = new YamlMapping();
        added.Add("flag", true);
        root.Add("extra", added);
        Assert.Equal(root.Descendants().OfType<YamlMapping>(), root.Descendants<YamlMapping>());
        Assert.Equal(root.Descendants().OfType<YamlScalar>(), root.Descendants<YamlScalar>());
        Assert.Equal(root.Descendants(), root.Descendants<YamlNode>());
    }

    [Fact]
    public void LargeScalarFollowedByDenseItemsPreservesEditsAcrossTheStream() {
        string prefix = "note: |-\n  " + new string('x', 65536) + "\n---\n";
        string items = string.Concat(Enumerable.Repeat("- {id: 1}\n", 5000));
        using var document = YamlDocument.Parse(prefix + items + "- {id: 2}\n");
        var mappings = document.Documents[1].Root.Descendants<YamlMapping>().ToArray();
        Assert.Equal(5001, mappings.Length);
        Assert.Equal("1", mappings[0][0].Value.AsString());
        mappings[5000]["id"] = 3;
        Assert.Equal(prefix + items + "- {id: 3}\n", document.ToString());
    }

    [Fact]
    public void TypedWalkFindsSequenceItemsAfterEarlyExit() {
        using var doc = YamlDocument.Parse("[1, [a, b], {x: 2}, [c, {y: 3}]]");
        var root = doc.Documents[0].Root;
        var first = root.Descendants<YamlMapping>().First();
        first["x"] = 4;
        Assert.Equal(3, root.Descendants<YamlSequence>().Count());
        Assert.Equal(new[] { "4", "3" }, root.Descendants<YamlMapping>().Select(m => m[0].Value.AsString()));
        Assert.Equal("[1, [a, b], {x: 4}, [c, {y: 3}]]", doc.ToString());
    }

    [Theory]
    [InlineData(1)]
    [InlineData(4)]
    public void PullReaderBoundsEncodingProbeAndRefills(int limit) {
        var options = new YamlReaderOptions { MaxInputBytes = limit };
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("\uFEFF\U0001F600 = 1"));
        Assert.Throws<OfficeLimitExceededException>(() => {
            using var reader = new YamlReader(stream, options);
            while (reader.Read()) { }
        });
        Assert.Equal(limit + 1L, stream.Position);

        using var text = new StringReader("   # trailing");
        Assert.Throws<OfficeLimitExceededException>(() => {
            using var reader = new YamlReader(text, options);
            while (reader.Read()) { }
        });
        Assert.Equal("   # trailing".Substring(limit + 1), text.ReadToEnd());
    }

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
            await Assert.ThrowsAsync<OfficeLimitExceededException>(() => YamlDocument.LoadAsync(source, options));
        } else {
            Assert.Throws<OfficeLimitExceededException>(() => YamlDocument.Load(source, options));
        }
        Assert.Equal(input.Length + 1L, source.Position);

        using var exact = new MemoryStream(Encoding.UTF8.GetBytes(input));
        using var document = asynchronous ? await YamlDocument.LoadAsync(exact, options) : YamlDocument.Load(exact, options);
        Assert.Equal(input, document.ToString());
    }
}
