using System.Text.Json.Nodes;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Yaml;
using OfficeIMO.Yaml.Tests.Conformance;
using Xunit;

namespace OfficeIMO.Data.Conversions.Tests;

// YAML to XML through the streaming route and the loaded document: comments and documents keep their place, and every
// value reads back at its path.
public class YamlXmlConversionTests {
    private static readonly XName Nil = XName.Get("nil", "http://www.w3.org/2001/XMLSchema-instance");

    [Theory]
    [InlineData("# top\na:\n  b: 1\n# end\n", "<!-- top--><a><b>1</b></a><!-- end-->")]
    [InlineData("# top\na: 1\nb: 2\n", "<!-- top--><root><a>1</a><b>2</b></root>")]
    [InlineData("a:\n  '@id': 1\n  # inside\n  '@version': 2\n  b: 3\n", "<a id=\"1\" version=\"2\"><!-- inside--><b>3</b></a>")]
    [InlineData("# one\na: 1\n---\n# two\nb: 2\n", "<!-- one--><root><item><a>1</a></item><!-- two--><item><b>2</b></item></root>")]
    [InlineData("# top\n- 1\n- 2\n", "<!-- top--><root><item>1</item><item>2</item></root>")]
    public void CommentsAndDocumentsKeepTheirPlace(string yaml, string expected) {
        (string xml, _) = Convert.Run(yaml, DataFormat.Yaml, DataFormat.Xml);
        Assert.Equal(expected, string.Concat(XDocument.Parse(xml).Nodes().Select(n => n.ToString(SaveOptions.DisableFormatting))));
    }

    [Fact]
    public void CommentOnlyYamlBecomesANullRoot() {
        (string xml, _) = Convert.Run("# only\n", DataFormat.Yaml, DataFormat.Xml);
        XDocument document = XDocument.Parse(xml);
        Assert.Equal(" only", Assert.IsType<XComment>(document.FirstNode).Value);
        Assert.Equal("true", document.Root!.Attribute(Nil)?.Value);
    }

    private static readonly Lazy<Dictionary<string, byte[]>> Yaml = new(() => {
        var files = YamlCorpus.Load().ToDictionary(file => file.Path, file => file.Yaml);
        files.Add("prometheus-kubernetes.yml", File.ReadAllBytes(Path.Combine(YamlAssetPaths.Root, "Merge", "Config", "prometheus-kubernetes.yml")));
        return files;
    });

    public static TheoryData<string> Files() {
        var files = new TheoryData<string>();
        foreach (string path in Yaml.Value.Keys) files.Add(path);
        return files;
    }

    [Theory]
    [MemberData(nameof(Files))]
    public void RealFilesReadBackFromXml(string path) {
        byte[] yaml = Yaml.Value[path];
        JsonNode? json = JsonNode.Parse(Convert.Run(yaml, DataFormat.Yaml, DataFormat.Json).Output);
        (string streamed, OfficeConversionReport report) = Convert.Run(yaml, DataFormat.Yaml, DataFormat.Xml);
        using YamlDocument document = YamlDocument.Load(new MemoryStream(yaml));
        using var modelled = new MemoryStream();
        document.SaveAsXml(modelled);
        modelled.Position = 0;

        bool wrapped = Convert.Codes(report).Contains(OfficeDiagnosticCodes.RootWrapped);
        var expected = new List<string>();
        if (json is JsonArray) Values(json, "/root/item", expected);
        else Values(json, wrapped || json is null ? "/root" : string.Empty, expected);
        Assert.Equal(expected, Values(XDocument.Parse(streamed)));
        Assert.Equal(expected, Values(XDocument.Load(modelled)));
    }

    private static void Values(JsonNode? node, string path, List<string> values) {
        switch (node) {
            case JsonObject members:
                int before = values.Count;
                foreach (KeyValuePair<string, JsonNode?> member in members) Values(member.Value, path + "/" + member.Key, values);
                // An object without values is an empty element; empty arrays inside it have no XML form and are reported.
                if (values.Count == before) values.Add(path + "=");
                break;
            case JsonArray items:
                foreach (JsonNode? item in items) Values(item, item is JsonArray ? path + "/item" : path, values);
                break;
            default:
                values.Add(path + "=" + (node is null ? "null" : node.ToString()));
                break;
        }
    }

    private static List<string> Values(XDocument document) {
        var values = new List<string>();
        Add(document.Root!, string.Empty);
        return values;

        void Add(XElement element, string parent) {
            string path = parent + "/" + XmlConvert.DecodeName(element.Name.LocalName);
            foreach (XElement child in element.Elements()) Add(child, path);
            if (!element.HasElements) values.Add(path + "=" + (element.Attribute(Nil) != null ? "null" : element.Value));
        }
    }
}
