using System.Text.Json.Nodes;
using OfficeIMO.Json;
using OfficeIMO.Yaml;
using Xunit;

namespace OfficeIMO.Data.Conversions.Tests;

public class JsonDataBridgeTests {
    [Fact]
    public void JsonDataAndJsonNodeConvertBothWaysWithExactNumbers() {
        using YamlDocument document = YamlDocument.Parse("name: app\nbig: 123456789012345678901234567890\nratio: 1.10\nflags: [true, false, ~]\nnested: {a: [1, {b: x}]}\n");
        JsonData data = document.ToJsonData();

        JsonNode? node = data.ToJsonNode();
        Assert.Equal("{\"name\":\"app\",\"big\":123456789012345678901234567890,\"ratio\":1.1,\"flags\":[true,false,null],\"nested\":{\"a\":[1,{\"b\":\"x\"}]}}",
            node!.ToJsonString());
        Assert.True(JsonData.DeepEquals(data, node.ToJsonData()));

        Assert.Null(JsonData.CreateNull().ToJsonNode());
        Assert.Equal(JsonDataKind.Null, ((JsonNode?)null).ToJsonData().Kind);
        Assert.Equal("\"NaN\"", JsonData.CreateNumber(double.NaN).ToJsonNode()!.ToJsonString());
    }
}
