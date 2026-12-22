using Xunit;

namespace OfficeIMO.Yaml.Tests;

// Consumers that report a file which does not load (Reader.Yaml, Markdown front matter, PowerShell) take the failure in
// the shared diagnostic form, next to the warnings of files that do load.
public class YamlExceptionTests {
    [Theory]
    [InlineData("a: [1, 2\n", "yaml-syntax-unexpected-token", "2:1")]
    [InlineData("a: 1\na: 2\n", "yaml-duplicate-key", "2:1")]
    [InlineData("a: *missing\n", "yaml-load-undefined-alias", "1:4")]
    [InlineData("[[[x]]]\n", "yaml-limit-exceeded", "1:3")]
    public void FailuresConvertToPositionedErrorDiagnosticsWithCatalogCodes(string yaml, string code, string location) {
        var options = new YamlLoadOptions { Strict = true, MaxDepth = 2 };
        Exception? error = Record.Exception(() => YamlDocument.Parse(yaml, options));

        OfficeDiagnostic diagnostic = error is OfficeLimitExceededException limit ? limit.ToDiagnostic() : Assert.IsType<YamlException>(error).ToDiagnostic();

        Assert.Equal(code, diagnostic.Code);
        Assert.Equal(OfficeDiagnosticSeverity.Error, diagnostic.Severity);
        Assert.Equal(location, diagnostic.Location);
        Assert.Equal("YAML", diagnostic.Format);
        // The location is a field of its own; the message keeps the source excerpt but not the position text.
        Assert.DoesNotContain("(line ", diagnostic.Message, StringComparison.Ordinal);
        Assert.EndsWith("^", diagnostic.Message, StringComparison.Ordinal);
    }

    // A U+0000 in the name of a directive once kept the scanner in place forever, so the read runs apart from the test.
    [Theory]
    [InlineData("%YA\0ML 1.2\n---\na\n")]
    [InlineData("%FOO b\0ar\n---\na\n")]
    public async Task ANulInADirectiveIsRejected(string yaml) {
        Task<Exception?> load = Task.Run<Exception?>(() => Record.Exception(() => YamlDocument.Parse(yaml)));
        Assert.Same(load, await Task.WhenAny(load, Task.Delay(TimeSpan.FromSeconds(30))));
        Assert.Equal(YamlErrorCodes.InvalidDirective, Assert.IsType<YamlException>(await load).Code);
    }
}
