using System.Text;
using OfficeIMO.Yaml.Tests.Conformance;
using Xunit;

namespace OfficeIMO.Yaml.Tests;

public class YamlReformatTests {
    public static TheoryData<string> Layouts => new() { "default", "indent4-indented", "compact-double-crlf", "indent3-single-nofinal" };

    private static YamlSaveOptions Layout(string name) => name switch {
        "indent4-indented" => new YamlSaveOptions { MappingIndent = 4, SequenceIndent = 6, SequenceDashOffset = 4 },
        "compact-double-crlf" => new YamlSaveOptions { SequenceIndent = 2, SequenceDashOffset = 0, QuoteStyle = YamlStyle.DoubleQuoted, NewLine = "\r\n" },
        "indent3-single-nofinal" => new YamlSaveOptions { MappingIndent = 3, SequenceIndent = 2, SequenceDashOffset = 0, QuoteStyle = YamlStyle.SingleQuoted, FinalNewline = false },
        _ => new YamlSaveOptions()
    };

    /// <summary>Reformats text the way a reformatting save does, accepting dropped comments inside flow collections.</summary>
    private static string Format(string yaml, YamlSaveOptions? options = null, YamlLoadOptions? loadOptions = null) {
        using YamlDocument document = YamlDocument.Parse(yaml, loadOptions);
        return Format(document, options);
    }

    private static string Format(YamlDocument document, YamlSaveOptions? options) {
        YamlSaveOptions save = options?.Clone() ?? new YamlSaveOptions();
        save.Reformat = true;
        save.LossPolicy = OfficeLossPolicy.Report;
        return document.ToYaml(save);
    }

    [Theory]
    [MemberData(nameof(Layouts))]
    public void FormattingTheCorpusKeepsValuesAndCommentsAndIsIdempotent(string layout) {
        YamlSaveOptions options = Layout(layout);
        int formatted = 0;
        foreach (YamlCorpusFile file in YamlCorpus.Load()) {
            string source = YamlTextTestHelpers.DecodeSuiteInput(file.Bytes);
            string once;
            try {
                once = Format(source, options);
            } catch (YamlException) {
                continue;
            }
            formatted++;
            string twice = Format(once, options);
            Assert.True(once == twice, file.Path + ": formatting again changed the text.");
            using YamlDocument before = YamlDocument.Parse(source);
            using YamlDocument after = YamlDocument.Parse(once);
            Assert.True(YamlValueEquivalence.SameValues(before, after), file.Path + ": formatting changed a value.");
            Assert.Equal(Comments(before), Comments(after));
            IReadOnlyList<YamlLintFinding> findings = YamlLinter.Lint(once, MatchingLint(options));
            Assert.True(findings.Count == 0, file.Path + ": " + string.Join("; ", findings));
        }
        Assert.True(formatted >= 17, "Only " + formatted + " corpus files were formatted.");
    }

    [Fact]
    public void FormattingTheSpecificationSuiteKeepsValuesAndIsIdempotent() {
        int formatted = 0;
        foreach (YamlTestSuiteCase test in YamlTestSuite.Load().Cases) {
            if (test.IsError) continue;
            string source = YamlTextTestHelpers.DecodeSuiteInput(test.Input);
            YamlDocument before;
            try {
                before = YamlDocument.Parse(source);
            } catch (YamlException) {
                continue;
            }
            using (before) {
                string once = Format(source);
                using YamlDocument after = YamlDocument.Parse(once);
                Assert.True(YamlValueEquivalence.SameValues(before, after), test.Id + ": formatting changed a value.");
                Assert.True(once == Format(once), test.Id + ": formatting again changed the text.");
                formatted++;
            }
        }
        Assert.True(formatted > 300, "Only " + formatted + " suite cases were formatted.");
    }

    [Fact]
    public void CommentAboveAnInlineRootStaysOnItsOwnLine() {
        Assert.Equal("# note\n!foo \"bar\"\n", Format("# note\n!foo \"bar\"\n"));
        Assert.Equal("---\n# note\n{a: 1}\n", Format("---\n# note\n{ a: 1 }\n"));
        Assert.Equal("---\n---\n", Format("---\n---\n"));
    }

    /// <summary>The structural rules the formatter promises to satisfy for its own layout.</summary>
    private static YamlLintOptions MatchingLint(YamlSaveOptions options) {
        var lint = new YamlLintOptions();
        foreach (YamlLintRuleOptions rule in lint.Rules) rule.Enabled = false;
        lint.Indentation.Enabled = true;
        lint.Indentation.Spaces = options.MappingIndent;
        lint.Indentation.Sequences = options.SequenceDashOffset switch {
            0 => YamlLintSequenceIndentation.NotIndented,
            > 0 => YamlLintSequenceIndentation.Indented,
            _ => YamlLintSequenceIndentation.Consistent
        };
        lint.TrailingSpaces.Enabled = true;
        lint.Tabs.Enabled = true;
        return lint;
    }

    private static string Comments(YamlDocument document) {
        var text = new StringBuilder();
        foreach (YamlDocumentPart part in document.Documents) {
            text.Append(part.LeadingComment).Append('|').Append(part.MarkerComment).Append('|').Append(part.TrailingComment).Append('\n');
            if (part.RootNode is null) continue;
            foreach (YamlNode node in part.RootNode.Descendants()) {
                if (node.LeadingComment is { } before) text.Append(before).Append('\n');
                if (node.TrailingComment is { } comment) text.Append(comment).Append('\n');
            }
        }
        return text.ToString();
    }

    [Fact]
    public void IndentWidthAndSequenceStyleAreApplied() {
        string yaml = "a:\n   b: 1\n   list:\n   - x\n   -   y\n";
        Assert.Equal("a:\n    b: 1\n    list:\n        - x\n        - y\n",
            Format(yaml, new YamlSaveOptions { MappingIndent = 4, SequenceIndent = 6, SequenceDashOffset = 4 }));
        Assert.Equal("a:\n  b: 1\n  list:\n  - x\n  - y\n",
            Format(yaml, new YamlSaveOptions { MappingIndent = 2, SequenceIndent = 2, SequenceDashOffset = 0 }));
    }

    [Fact]
    public void QuoteStyleChangesQuotesButNotValues() {
        string yaml = "a: 'one'\nb: \"two\"\nc: \"bell\\a\"\nd: plain\ne: 'yes'\n";
        Assert.Equal("a: \"one\"\nb: \"two\"\nc: \"bell\\a\"\nd: plain\ne: \"yes\"\n", Format(yaml, new YamlSaveOptions { QuoteStyle = YamlStyle.DoubleQuoted }));
        // The bell character needs a double-quoted escape, so that value keeps its double quotes.
        Assert.Equal("a: 'one'\nb: 'two'\nc: \"bell\\a\"\nd: plain\ne: 'yes'\n", Format(yaml, new YamlSaveOptions { QuoteStyle = YamlStyle.SingleQuoted }));
        Assert.Equal(yaml, Format(yaml));
    }

    [Fact]
    public void AnchorsTagsAndCommentsSurvive() {
        string yaml = "# header\n\nbase: &base\n    port: 80   # http\nweb:\n    <<: *base\n    when: !!str 2024-01-01\n    run: !Ref name\n";
        Assert.Equal("# header\n\nbase: &base\n  port: 80 # http\nweb:\n  <<: *base\n  when: !!str 2024-01-01\n  run: !Ref name\n",
            Format(yaml, new YamlSaveOptions { MappingIndent = 2 }));
    }

    [Fact]
    public void LineEndingAndFinalNewlineAreApplied() {
        Assert.Equal("a: 1\r\nb: 2\r\n", Format("a: 1\nb: 2\n", new YamlSaveOptions { NewLine = "\r\n" }));
        Assert.Equal("a: 1\nb: 2\n", Format("a: 1\r\nb: 2\r\n", new YamlSaveOptions { NewLine = "\n" }));
        Assert.Equal("a: 1\r\nb: 2\r\n", Format("a: 1\r\nb: 2\r\n"));
        Assert.Equal("a: 1\nb: 2", Format("a: 1\nb: 2\n", new YamlSaveOptions { FinalNewline = false }));
        // The line break is part of the block scalar's value, so it stays.
        Assert.Equal("a: |\n  text\n", Format("a: |\n  text\n", new YamlSaveOptions { FinalNewline = false }));
    }

    [Fact]
    public void FormattingAnEditedDocumentIncludesTheEdits() {
        using YamlDocument document = YamlDocument.Parse("a:\n    b: 1\n");
        document.Set("a.c", "new");
        Assert.Equal("a:\n  b: 1\n  c: new\n", Format(document, new YamlSaveOptions { MappingIndent = 2 }));
        Assert.Equal("a:\n    b: 1\n    c: new\n", document.ToString());
    }

    [Fact]
    public void InvalidYamlThrows() {
        Assert.Throws<YamlException>(() => Format("a: [1, 2\n"));
    }
}
