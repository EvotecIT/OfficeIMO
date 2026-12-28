using System.Text.RegularExpressions;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Tool.Mcp;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class McpToolNamingTests {
    // Saved prompts and agent configurations call tools by name, so every name reads officeimo_<verb>[_<object>].
    private static readonly HashSet<string> Verbs = new(StringComparer.Ordinal) {
        "add", "assemble", "check", "compare", "convert", "crop", "decrypt", "edit", "export", "extract", "fetch", "flatten", "inspect",
        "list", "ocr", "optimize", "plan", "protect", "redline", "remove", "repair", "sanitize", "search", "sign", "split", "view"
    };

    [Fact]
    public void EveryToolNameStartsWithAVerb() {
        var tools = McpToolRegistration.Create(new OfficeImoMcpTools(new OfficeImoAgentService(new AgentPathPolicy([Path.GetTempPath()]))));
        Assert.NotEmpty(tools);
        foreach (string name in tools.Select(tool => tool.ProtocolTool.Name)) {
            Assert.Matches(new Regex("^officeimo_[a-z]+(_[a-z0-9]+)*$"), name);
            Assert.True(Verbs.Contains(name.Split('_')[1]), name + " does not start with a verb.");
        }
    }
}
