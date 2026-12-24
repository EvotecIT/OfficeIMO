using System.Text;
using Xunit;

namespace OfficeIMO.Yaml.Tests;

// The suite contains no alias bomb, cycle or oversized input, so the model's own limits are proven here.
public class YamlDocumentLimitTests {
    /// <summary>Nine levels of nine aliases each: about 387 million nodes when resolved, a few hundred bytes of source.</summary>
    private static string BillionLaughs() {
        var text = new StringBuilder("a: &a [\"lol\",\"lol\",\"lol\",\"lol\",\"lol\",\"lol\",\"lol\",\"lol\",\"lol\"]\n");
        for (char level = 'b'; level <= 'i'; level++) {
            char previous = (char)(level - 1);
            text.Append(level).Append(": &").Append(level).Append(" [");
            for (int i = 0; i < 9; i++) text.Append(i == 0 ? "*" : ",*").Append(previous);
            text.Append("]\n");
        }
        return text.ToString();
    }

    [Fact]
    public void SerializerStreamOutputStopsAtTheWriterLimit() {
        var options = new YamlSerializerOptions { WriterOptions = new YamlWriterOptions { MaxOutputBytes = 16 } };
        var values = new Dictionary<string, string> { ["first"] = new string('a', 64), ["second"] = "b" };
        for (int attempt = 0; attempt < 2; attempt++) {
            // The second attempt reuses this thread's pooled stream writer.
            Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => YamlSerializer.Serialize(new MemoryStream(), values, options)).LimitName);
        }
    }

    [Fact]
    public void PartialLayoutOverridesAreCheckedAgainstTheInferredLayout() {
        using YamlDocument document = YamlDocument.Parse("key:\n  - item\n");
        string output = document.ToYaml(new YamlSaveOptions { Reformat = true, SequenceDashOffset = 2 });
        Assert.Equal("key:\n  - item\n", output.Replace("\r\n", "\n"));
        Assert.Throws<ArgumentException>(() => document.ToYaml(new YamlSaveOptions { Reformat = true, SequenceIndent = 2, SequenceDashOffset = 2 }));
    }

    [Fact]
    public void ReformatRefusesToDropAFlowCommentUnlessLossIsAllowed() {
        const string yaml = "# header\n\nkept: 1 # note\nflow: [a, # after a\n  b]\n";
        using YamlDocument document = YamlDocument.Parse(yaml);
        Assert.Equal(yaml, document.ToYaml(new YamlSaveOptions()));
        Assert.Throws<OfficeConversionException>(() => document.ToYaml(new YamlSaveOptions { Reformat = true }));
        OfficeConversionReport? report = null;
        string output = document.ToYaml(new YamlSaveOptions { Reformat = true, LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value });
        Assert.Equal("Comments", Assert.Single(report!.Diagnostics).Location);
        Assert.Contains("# note", output);
        Assert.DoesNotContain("after a", output);

        // Removing the collection removes its comment on purpose, so nothing is lost.
        ((YamlMapping)document.Root!).Remove("flow");
        Assert.Contains("# note", document.ToYaml(new YamlSaveOptions { Reformat = true }));
    }

    [Fact]
    public void AliasBombFailsWhileLoadingWithoutExpanding() {
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => YamlDocument.Parse(BillionLaughs()));
        Assert.Equal(nameof(YamlLoadOptions.MaxAliasExpansion), error.LimitName);
        Assert.Equal(100_000, error.Limit);
        Assert.True(error.Position!.Value.Line > 1);
    }

    // Each alias counts the nodes its anchor stands for, nested aliases included: *a stands for 2 nodes and *b for
    // 1 + 2 + 2 = 5, so the three aliases stand for 9.
    [Fact]
    public void AliasExpansionCountsNestedAliasesAtEveryUse() {
        const string yaml = "a: &a [x]\nb: &b [*a, *a]\nc: *b\n";
        YamlDocument.Parse(yaml, new YamlLoadOptions { MaxAliasExpansion = 9 });
        Assert.Throws<OfficeLimitExceededException>(() => YamlDocument.Parse(yaml, new YamlLoadOptions { MaxAliasExpansion = 8 }));
    }

    [Fact]
    public void AliasExpansionIsCountedPerDocument() {
        const string document = "a: &a [x, y]\nb: [*a, *a, *a]\n";
        YamlDocument.Parse(document + "---\n" + document, new YamlLoadOptions { MaxAliasExpansion = 9 });
    }

    [Fact]
    public void AliasInsideItsOwnAnchorIsRejectedAsRecursive() {
        YamlException error = Assert.Throws<YamlException>(() => YamlDocument.Parse("&a [x, *a]\n"));
        Assert.Equal(YamlErrorCodes.RecursiveAlias, error.Code);
    }

    [Theory]
    [InlineData("a: *missing\n")]
    [InlineData("a: &x 1\n---\nb: *x\n")]
    public void AliasWithoutAnAnchorBeforeItInItsDocumentFails(string yaml) {
        YamlException error = Assert.Throws<YamlException>(() => YamlDocument.Parse(yaml));
        Assert.Equal(YamlErrorCodes.UndefinedAlias, error.Code);
    }

    // "a: [1, 2]" has five nodes: the mapping, the key, the sequence and two items. Aliases count as nodes, and each
    // document of a stream has its own count.
    [Theory]
    [InlineData("a: [1, 2]\n", 5)]
    [InlineData("a: &x 1\nb: *x\n", 5)]
    [InlineData("a: [1, 2]\n---\na: [1, 2]\n", 5)]
    public void NodeCountBeyondTheLimitFails(string yaml, int nodes) {
        YamlDocument.Parse(yaml, new YamlLoadOptions { MaxNodes = nodes });
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => YamlDocument.Parse(yaml, new YamlLoadOptions { MaxNodes = nodes - 1 }));
        Assert.Equal(nameof(YamlLoadOptions.MaxNodes), error.LimitName);
    }

    [Fact]
    public async Task StreamLargerThanTheInputLimitFailsForSyncAndAsyncLoads() {
        byte[] yaml = Encoding.UTF8.GetBytes("a: " + new string('b', 200) + "\n");
        var options = new YamlLoadOptions { MaxInputBytes = 100 };
        Assert.Throws<OfficeLimitExceededException>(() => YamlDocument.Load(new MemoryStream(yaml), options));
        await Assert.ThrowsAsync<OfficeLimitExceededException>(() => YamlDocument.LoadAsync(new MemoryStream(yaml), options));
    }

    [Fact]
    public void RepeatingOneLongTextThroughAliasesCountsItsLength() {
        // 200 KB of input that stands for 2 GB of text wherever the aliases are written out.
        string yaml = "a: &a \"" + new string('x', 200_000) + "\"\nl:\n" + string.Concat(Enumerable.Repeat("- *a\n", 10_000));
        var error = Assert.Throws<OfficeLimitExceededException>(() => YamlDocument.Parse(yaml));
        Assert.Equal(nameof(YamlLoadOptions.MaxAliasExpansion), error.LimitName);
    }

    [Fact]
    public void AnEndlessTagPrefixIsRefused() {
        string yaml = "%TAG !e! tag:" + new string('x', 5_000) + "\n---\n!e!a b\n";
        Assert.Equal(YamlErrorCodes.InvalidDirective, Assert.Throws<YamlException>(() => YamlDocument.Parse(yaml)).Code);
    }

    // With a search from the start for each document this takes minutes.
    [Fact]
    public void AFileWithVeryManyDocumentsReformats() {
        const int count = 300_000;
        string text = YamlDocument.Parse(string.Concat(Enumerable.Repeat("---\na: 1\n", count))).ToYaml(new YamlSaveOptions { Reformat = true });
        Assert.Equal(count, YamlDocument.Parse(text).Documents.Count);
    }
}
