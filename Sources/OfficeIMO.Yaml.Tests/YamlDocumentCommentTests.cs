using Xunit;

namespace OfficeIMO.Yaml.Tests;

// Comment attachment is a model rule with no suite equivalent; each case pins one clause of the documented rule.
public class YamlDocumentCommentTests {
    private const string Yaml = """
        # file header
        apiVersion: v1 # trailing on value
        # above metadata

        metadata:
          # above name
          name: web
          labels: # on labels key
            app: web
        items:
          # above first item
          - one
          - two # after two
          # above three
          - three
        script: | # header comment
          echo hi
        # after the script
        empty: # on empty value
        flow: [a, # after a
          b]
        # footer
        """;

    private static readonly YamlDocument Document = YamlDocument.Parse(Yaml + "\n");

    private static YamlNode Key(string path) {
        int dot = path.LastIndexOf('.');
        YamlMapping parent = dot < 0 ? Document.Root!.AsMapping() : Document.Select(path.Substring(0, dot))!.AsMapping();
        string name = dot < 0 ? path : path.Substring(dot + 1);
        foreach (YamlMappingEntry entry in parent) {
            if (entry.Key.AsString() == name) return entry.Key;
        }
        throw new KeyNotFoundException(path);
    }

    [Theory]
    [InlineData("apiVersion", "file header")]
    [InlineData("metadata.name", "above name")]
    [InlineData("empty", "after the script")]
    public void CommentsOnTheirOwnLinesLeadTheNextKey(string key, string comment) {
        Assert.Equal(comment, Key(key).LeadingComment);
        Assert.Equal(comment, Document.Select(key)!.LeadingComment);
    }

    [Fact]
    public void CommentsThatABlankLineSeparatesBelongToNoEntry() {
        Assert.Null(Key("metadata").LeadingComment);
        Assert.True(Key("metadata").SpaceBefore);
    }

    [Fact]
    public void FirstEntriesShareCommentsWithTheirSequenceItemOrRoot() {
        Assert.Equal("file header", Document.Root!.LeadingComment);
        Assert.Null(Document.Select("items")!.LeadingComment);
        Assert.Equal("above first item", Document.Select("items[0]")!.LeadingComment);
        Assert.Equal("above three", Document.Select("items[2]")!.LeadingComment);
        Assert.Null(Document.Select("items[1]")!.LeadingComment);
    }

    [Theory]
    [InlineData("apiVersion", "trailing on value")]
    [InlineData("items[1]", "after two")]
    [InlineData("script", "header comment")]
    [InlineData("empty", "on empty value")]
    [InlineData("flow[0]", "after a")]
    [InlineData("metadata.labels", "on labels key")]
    public void TrailingCommentsBelongToTheNodeEndingOnTheirLine(string path, string comment) {
        Assert.Equal(comment, Document.Select(path)!.TrailingComment);
    }

    [Fact]
    public void KeysKeepTrailingCommentsOnlyWhenTheirValueStartsLater() {
        Assert.Equal("on labels key", Key("metadata.labels").TrailingComment);
        Assert.Null(Key("empty").TrailingComment);
        Assert.Null(Document.Select("flow[1]")!.TrailingComment);
        Assert.Null(Document.Select("flow[1]")!.LeadingComment);
    }

    [Fact]
    public void DocumentMarkersBoundTheRootsComments() {
        YamlDocument document = YamlDocument.Parse("# before marker\n---   # on marker\n# above root\nkey: v\n");
        YamlNode key = document.Root!.AsMapping()[0].Key;
        YamlDocumentPart part = document.Documents[0];
        Assert.Equal("above root", key.LeadingComment);
        Assert.Equal("before marker", part.LeadingComment);
        Assert.Equal("on marker", part.MarkerComment);
        Assert.Null(key.TrailingComment);

        part.LeadingComment("header").MarkerComment("generated");
        document.Set("key", "w");
        Assert.Equal("# header\n---   # generated\n# above root\nkey: w\n", document.ToString());
        part.MarkerComment(null);
        Assert.Equal("# header\n---\n# above root\nkey: w\n", document.ToString());

        // A root on the '---' line owns the comment there.
        YamlDocument inline = YamlDocument.Parse("--- value # note\n");
        Assert.Null(inline.Documents[0].MarkerComment);
        Assert.Equal("note", inline.Root!.TrailingComment);
        Assert.Throws<InvalidOperationException>(() => inline.Documents[0].MarkerComment("x"));
    }

    [Fact]
    public void BlankLineSeparatesTheDocumentHeaderFromTheFirstEntry() {
        YamlDocument document = YamlDocument.Parse("# license\n# text\n\n# about a\na: 1\nb: 2\n# footer\n");
        Assert.Equal("license\ntext", document.Documents[0].LeadingComment);
        Assert.Equal("about a", document.Select("a")!.LeadingComment);
        Assert.True(document.Select("a")!.SpaceBefore);
        Assert.Equal("footer", document.Documents[0].TrailingComment);
    }

    [Fact]
    public void AnchoredBlockCollectionsKeepTheirFirstEntrysComments() {
        YamlDocument document = YamlDocument.Parse("base:\n  # about base\n  &b\n  # first\n  x: 1\n");
        Assert.Equal("first", document.Select("base")!.AsMapping()[0].Key.LeadingComment);
    }
}
