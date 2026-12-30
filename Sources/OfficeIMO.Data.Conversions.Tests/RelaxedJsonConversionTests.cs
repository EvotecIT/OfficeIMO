using System.Text;
using System.Text.Json;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Json;
using Xunit;

namespace OfficeIMO.Data.Conversions.Tests;

// Files named .jsonc and .json5 are read with the syntax of their extension; everything else stays strict.
public sealed class RelaxedJsonConversionTests : IDisposable {
    private const string Comments = "// servers\n[\n  {\"name\": \"web\", \"port\": 8080, \"load\": 1.50}, /* spare */\n  {\"name\": \"api\", \"port\": 8081, \"load\": 2},\n]\n";
    private const string Json5 = "// servers\n[\n  {name: 'web', port: 0x1F90, load: 1.50},\n  {name: 'api', port: +8081, load: 2.},\n]\n";
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "officeimo-relaxed-json-" + Guid.NewGuid().ToString("N"));

    public RelaxedJsonConversionTests() => Directory.CreateDirectory(_directory);

    public void Dispose() => Directory.Delete(_directory, recursive: true);

    [Theory]
    [InlineData("in.jsonc", Comments)]
    [InlineData("in.json5", Json5)]
    public void FilesConvertToOrdinaryData(string name, string content) {
        string input = Write(name, content);
        foreach ((string extension, string expected) in new[] {
            (".json", "[{\"name\":\"web\",\"port\":8080,\"load\":1.50},{\"name\":\"api\",\"port\":8081,\"load\":2}]"),
            (".yaml", "- name: web\n  port: 8080\n  load: 1.50\n- name: api\n  port: 8081\n  load: 2\n"),
            (".csv", "name,port,load\nweb,8080,1.50\napi,8081,2\n")
        }) {
            string direct = Path.Combine(_directory, "direct" + extension), routed = Path.Combine(_directory, "routed" + extension);

            DataConversion.Convert(input, direct);
            OfficeConverter.Convert(input, routed);

            string text = File.ReadAllText(direct);
            Assert.Equal(expected, extension == ".json" ? Compact(text) : text.Replace("\r\n", "\n"));
            Assert.Equal(text, File.ReadAllText(routed));
        }

        using StructuredDataReader rows = StructuredDataReader.Open(input);
        Assert.True(rows.Read());
        Assert.Equal("web", rows.GetValue(0));
        Assert.True(rows.Read());
        Assert.False(rows.Read());
    }

    [Fact]
    public void JsonReaderSettingsAddToTheSyntaxOfTheExtension() {
        string input = Write("deep.jsonc", "// kept\n[[1,],]\n");
        string output = Path.Combine(_directory, "deep.yaml");
        DataConversion.Convert(input, output, new DataConversionOptions { JsonReader = new JsonReaderOptions { CommentHandling = JsonCommentHandling.Allow } });
        Assert.Contains("#  kept", File.ReadAllText(output), StringComparison.Ordinal);

        var shallow = new DataConversionOptions { JsonReader = new JsonReaderOptions { MaxDepth = 1 }, FileConflict = OfficeFileConflictPolicy.Replace };
        foreach (string path in new[] { input, Write("deep.json5", "[\n [1]]") }) {
            Assert.Throws<InvalidDataException>(() => DataConversion.Convert(path, output, shallow));
            shallow.JsonReader = new JsonReaderOptions { MaxDepth = 2 };
            DataConversion.Convert(path, output, shallow);
            shallow.JsonReader = new JsonReaderOptions { MaxDepth = 1 };
        }
    }

    [Fact]
    public void InvalidJson5NamesTheMistakeAndItsPosition() {
        string output = Path.Combine(_directory, "out.yaml");

        InvalidDataException infinity = Assert.Throws<InvalidDataException>(() => DataConversion.Convert(Write("a.json5", "{\n  a: Infinity}"), output));
        Assert.Contains("Infinity and NaN cannot be read", infinity.Message, StringComparison.Ordinal);
        Assert.Contains("line 2, column 6", infinity.Message, StringComparison.Ordinal);
        Assert.Contains("Duplicate", Assert.Throws<InvalidDataException>(() => DataConversion.Convert(Write("b.json5", "{a: 1, 'a': 2}"), output)).Message, StringComparison.Ordinal);
        File.WriteAllBytes(Path.Combine(_directory, "c.json5"), new byte[] { (byte)'"', 0xFF, (byte)'"' });
        Assert.Contains("UTF-8", Assert.Throws<InvalidDataException>(() => DataConversion.Convert(Path.Combine(_directory, "c.json5"), output)).Message, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void PlainJsonFilesAndStreamsStayStrict() {
        string input = Write("strict.json", Comments);

        Assert.Throws<InvalidDataException>(() => DataConversion.Convert(input, Path.Combine(_directory, "strict.yaml")));
        Assert.Throws<InvalidDataException>(() => Convert.Run(Json5, DataFormat.Json, DataFormat.Yaml));
    }

    [Theory]
    [InlineData(".jsonc")]
    [InlineData(".json5")]
    public void FilesWithCommentsAreNotWritten(string extension) {
        string input = Write("in.yaml", "a: 1\n"), existing = Write("settings" + extension, "// keep me\n{}");
        var replace = new DataConversionOptions { FileConflict = OfficeFileConflictPolicy.Replace };

        foreach (Action write in new Action[] {
            () => DataConversion.Convert(input, existing, replace),
            () => OfficeConverter.Convert(input, existing, new OfficeConversionOptions { FileConflict = OfficeFileConflictPolicy.Replace }),
            () => DataConversionEngine.SaveToPath(existing, replace, static _ => throw new InvalidOperationException("Nothing may be written."))
        }) {
            Assert.Contains("comments of an existing file would be lost", Assert.Throws<NotSupportedException>(write).Message, StringComparison.Ordinal);
        }

        Assert.Equal("// keep me\n{}", File.ReadAllText(existing));
        Assert.DoesNotContain(extension, DataConversion.SupportedExtensions(output: true));
        Assert.Contains(extension, DataConversion.SupportedExtensions(output: false));
    }

    private static string Compact(string json) => json.Replace("\r", string.Empty).Replace("\n", string.Empty).Replace(" ", string.Empty);

    private string Write(string name, string content) {
        string path = Path.Combine(_directory, name);
        File.WriteAllText(path, content, new UTF8Encoding(false));
        return path;
    }
}
