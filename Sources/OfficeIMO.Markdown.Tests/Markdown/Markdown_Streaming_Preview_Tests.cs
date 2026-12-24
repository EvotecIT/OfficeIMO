using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class MarkdownStreamingPreviewTests {
    [Fact]
    public void NormalizePartial_RepairsLineStartBulletsConservatively() {
        const string markdown = "-AD1\nstarkes Muster\n—** AD2** eher Secure-Channel";

        var normalized = NormalizePartial(markdown);

        Assert.Equal("- AD1 starkes Muster\n- **AD2** eher Secure-Channel", normalized);
    }

    [Fact]
    public void NormalizePartial_RepairsSignalFlowTypographyArtifacts() {
        var markdown = string.Join("\n", [
            "- Signal **Catalog count includes hidden/disabled/deprecated rules -> **Why it matters:**external/custom rules can drift or disappear between hosts ->**Next action:**break down `rule_origin` (`builtin` vs `external`) and confirm expected external rules are present.**",
            "- TestimoX rules available ****359****"
        ]);

        var normalized = NormalizePartial(markdown);

        var expected = string.Join("\n", [
            "- Signal **Catalog count includes hidden/disabled/deprecated rules** -> **Why it matters:** external/custom rules can drift or disappear between hosts -> **Next action:** break down `rule_origin` (`builtin` vs `external`) and confirm expected external rules are present.",
            "- TestimoX rules available **359**"
        ]);

        Assert.Equal(expected, normalized);
    }

    [Fact]
    public void NormalizePartial_DoesNotRewriteSignalFlowTypographyInsideFencedCode() {
        const string markdown = """
```text
- Signal **Catalog count includes hidden rules -> **Why it matters:**external drift ->**Next action:**compare inventories.**
- TestimoX rules available ****359****
```
""";

        var normalized = NormalizePartial(markdown);

        Assert.Equal(markdown, normalized);
    }

    [Fact]
    public void NormalizePartial_LeavesFenceAfterUnclosedCodeAlone() {
        const string markdown = "Total ****12**** from `a\n```text\n****b****\n```";

        Assert.Equal("Total **12** from `a\n```text\n****b****\n```", NormalizePartial(markdown));
    }

    [Fact]
    public void NormalizePartial_LeavesCodeThatIsNotClosedYetAlone() {
        const string markdown = "Total ****12**** from `a ****b****\n****c****";

        Assert.Equal("Total **12** from `a ****b****\n****c****", NormalizePartial(markdown));
    }

    [Fact]
    public void NormalizePartial_AppliesOnlyEnabledRepairs() {
        const string markdown = "-AD1\nTotal ****12****";

        Assert.Equal(markdown, MarkdownInputNormalizer.Normalize(markdown, new MarkdownInputNormalizationOptions(), isPartial: true));
    }

    private static string NormalizePartial(string markdown) => MarkdownInputNormalizer.Normalize(
        markdown,
        new MarkdownInputNormalizationOptions().ApplyPreset(MarkdownInputNormalizationPreset.IntelligenceXTranscript),
        isPartial: true);
}
