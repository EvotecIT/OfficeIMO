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

    [Fact]
    public void JsonValuesHoldingClrValuesConvertAsTheirJsonText() {
        var guid = new Guid("0f8fad5b-d9cb-469f-a165-70867728950e");
        var node = new JsonObject {
            ["when"] = JsonValue.Create(new DateTime(2026, 12, 6, 8, 30, 0, DateTimeKind.Utc)),
            ["id"] = JsonValue.Create(guid),
            ["list"] = JsonValue.Create(new[] { 1, 2 }),
            ["map"] = JsonValue.Create(new Dictionary<string, string> { ["k"] = "v" })
        };

        JsonData data = node.ToJsonData();

        Assert.Equal("2026-12-06T08:30:00Z", data.Properties.Single(p => p.Key == "when").Value.GetString());
        Assert.Equal(guid.ToString(), data.Properties.Single(p => p.Key == "id").Value.GetString());
        Assert.Equal("{\"when\":\"2026-12-06T08:30:00Z\",\"id\":\"" + guid + "\",\"list\":[1,2],\"map\":{\"k\":\"v\"}}", data.ToJsonNode()!.ToJsonString());
    }
}
