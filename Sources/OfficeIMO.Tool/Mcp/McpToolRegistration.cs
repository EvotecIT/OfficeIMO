using System.Reflection;
using System.Text.Json;
using System.Text.Json.Nodes;
using ModelContextProtocol.Server;
using OfficeIMO.Tool.Agent;

namespace OfficeIMO.Tool.Mcp;

/// <summary>Creates the published tools with output schemas that describe the results they return.</summary>
internal static class McpToolRegistration {
    internal static IReadOnlyList<McpServerTool> Create(OfficeImoMcpTools target) {
        JsonSerializerOptions serializer = AgentJson.CreateSerializerOptions();
        var tools = new List<McpServerTool>();
        foreach (MethodInfo method in typeof(OfficeImoMcpTools).GetMethods(BindingFlags.Public | BindingFlags.Instance)) {
            if (method.GetCustomAttribute<McpServerToolAttribute>() is null) continue;
            McpServerTool tool = McpServerTool.Create(method, target, new McpServerToolCreateOptions { SerializerOptions = serializer });
            if (tool.ProtocolTool.OutputSchema is { } schema) {
                JsonNode node = JsonNode.Parse(schema.GetRawText())!;
                MakeOmittedValuesOptional(node);
                tool.ProtocolTool.OutputSchema = JsonSerializer.SerializeToElement(node, AgentJsonContext.Default.JsonNode);
            }
            tools.Add(tool);
        }
        return tools;
    }

    // Results leave out empty values, but the generated schema lists every constructor value of a record as required.
    private static void MakeOmittedValuesOptional(JsonNode? node) {
        if (node is JsonArray items) {
            foreach (JsonNode? item in items) MakeOmittedValuesOptional(item);
        } else if (node is JsonObject schema) {
            if (schema["required"] is JsonArray required && schema["properties"] is JsonObject properties) {
                for (int index = required.Count - 1; index >= 0; index--)
                    if (properties[required[index]!.GetValue<string>()]?["type"] is JsonArray types
                        && types.Any(type => type!.GetValue<string>() == "null")) required.RemoveAt(index);
                if (required.Count == 0) schema.Remove("required");
            }
            foreach (KeyValuePair<string, JsonNode?> child in schema) MakeOmittedValuesOptional(child.Value);
        }
    }
}
