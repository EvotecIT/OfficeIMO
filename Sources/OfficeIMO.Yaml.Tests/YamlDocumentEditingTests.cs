using Xunit;

namespace OfficeIMO.Yaml.Tests;

// Editing contracts the scripted corpus edits do not reach: exact output for the documented examples, value equality
// keeping source spellings, layout inference for new nodes, path editing, anchors and the shared-node diagnostic.
public class YamlDocumentEditingTests {
    [Fact]
    public void AMergeKeyAddedToALargeMappingSuppliesItsValues() {
        using var document = YamlDocument.Parse("%YAML 1.1\n---\n" + string.Concat(Enumerable.Range(0, 12).Select(index => "key" + index + ": 1\n")));
        var map = document.Root!.AsMapping();
        Assert.False(map.ContainsKey("port"));

        map.Add(new YamlScalar("<<", YamlStyle.Plain), new YamlMapping { ["port"] = 80 });

        Assert.True(map.ContainsKey("port"));
    }

    [Fact]
    public void AnAliasedKeyAddedToALargeMappingFollowsItsAnchor() {
        using var document = YamlDocument.Parse("name: &name old\nmap:\n" + string.Concat(Enumerable.Range(0, 12).Select(index => "  key" + index + ": 1\n")));
        var root = document.Root!.AsMapping();
        var map = root["map"].AsMapping();
        Assert.False(map.ContainsKey("old"));
        map.Add(new YamlAlias(root["name"]), new YamlScalar("1"));

        root["name"] = "new";
        Assert.True(map.ContainsKey("new"));

        root["name"] = "newer";
        Assert.True(map.ContainsKey("newer"));
        Assert.False(map.ContainsKey("new"));

        root["name"] = "newest";
        map.Add("extra", 2);
        Assert.True(map.ContainsKey("newest"));
    }

    [Fact]
    public void AKeyChangedBeforeItsMappingJoinsADocumentIsFound() {
        var map = new YamlMapping();
        for (int index = 0; index < 12; index++) map.Add("key" + index, index);

        map.RenameKey("key0", "renamed");
        Assert.True(map.ContainsKey("renamed"));
        Assert.False(map.ContainsKey("key0"));

        map[1].Key.AsScalar().SetValue("other");
        map.Add("extra", 12);
        Assert.True(map.ContainsKey("other"));

        Assert.Throws<ArgumentException>(() => map[1].Key.AsScalar().SetValue("key5"));
        Assert.True(map.ContainsKey("other"));
    }

    [Fact]
    public void AnAliasedKeyOutsideADocumentFollowsItsAnchor() {
        var anchored = new YamlScalar("old").Anchor("name");
        var map = new YamlMapping();
        map.Add(new YamlAlias(anchored), 1);
        for (int index = 0; index < 12; index++) map.Add("key" + index, index);
        Assert.True(map.ContainsKey("old"));

        anchored.AsScalar().SetValue("new");
        Assert.True(map.ContainsKey("new"));
        Assert.False(map.ContainsKey("old"));
    }

    [Fact]
    public void AKeyThatBecomesAMergeKeyIsFollowedInAnIndexedMapping() {
        using var document = YamlDocument.Parse("base: &base\n  shared: 1\nmap:\n  parent: *base\n" + string.Concat(Enumerable.Range(0, 12).Select(index => "  key" + index + ": 1\n")));
        var root = document.Root!.AsMapping();
        var map = root["map"].AsMapping();
        Assert.False(map.ContainsKey("shared"));

        map[0].Key.SetTag("tag:yaml.org,2002:merge");
        Assert.True(map.ContainsKey("shared"));
        map[0].Key.SetTag(null);
        map.Add("extra", 1);
        Assert.False(map.ContainsKey("shared"));

        // Outside a document '<<' is an ordinary key; the document it joins makes it a merge key.
        var added = new YamlMapping();
        added.Add(new YamlScalar("<<", YamlStyle.Plain), new YamlAlias(root["base"]));
        for (int index = 0; index < 12; index++) added.Add("key" + index, index);
        Assert.False(added.ContainsKey("shared"));
        root.Add("added", added);
        Assert.True(added.ContainsKey("shared"));
    }

    [Fact]
    public void EveryKeyIsFoundWhileALargeMappingGrows() {
        using var document = YamlDocument.Parse("start: 0\nremoved: x\n");
        var map = document.Root!.AsMapping();
        for (int index = 0; index < 500; index++) {
            map.Add("key" + index, index);
            Assert.True(map.ContainsKey("key" + index));
            Assert.False(map.ContainsKey("key" + (index + 1)));
            if (index == 100) map.Remove("removed");
        }

        Assert.False(map.ContainsKey("removed"));
        Assert.Throws<ArgumentException>(() => map.Add("key250", 1));
        for (int index = 0; index < 500; index++) Assert.Equal(index.ToString(), map["key" + index].ToString()!.Trim());
    }

    [Fact]
    public void FirstMappingEntryKeepsIdentityAcrossEditsAndLaterAliasReads() {
        const string input = "first: &a original\nsecond: 2\nthird: 3\nlast: *a\n";
        using var document = YamlDocument.Parse(input);
        var map = document.Root!.AsMapping();
        var first = map[0].Value.AsScalar();
        first.Value("changed");
        Assert.Equal(input.Replace("original", "changed"), document.ToString());
        Assert.Same(first, Assert.IsType<YamlAlias>(map[3].Value).Target);
        Assert.Same(first, map[0].Value);
        map.RemoveAt(1);
        Assert.Same(first, Assert.IsType<YamlAlias>(map[2].Value).Target);

        using var other = YamlDocument.Parse("one: 1\ntwo: 2\nthree: 3\nfour: 4\n");
        other.Root!.AsMapping().RemoveAt(0);
        Assert.Equal("two: 2\nthree: 3\nfour: 4\n", other.ToString());
    }

    [Fact]
    public void MergeAndSharedEditNotesKeepOriginalOrderAndAnchorName() {
        using var document = YamlDocument.Parse("base: &original {x: 1}\ncopy: {<<: *original}\n");
        var shared = document.Root!.AsMapping()[0].Value;
        shared.AsMapping()["x"] = 2;
        shared.Anchor("renamed");
        Assert.Collection(document.Diagnostics,
            note => Assert.Equal(OfficeDiagnosticCodes.YamlMergeKeyWithoutDirective, note.Code),
            note => {
                Assert.Equal(OfficeDiagnosticCodes.YamlAliasedNodeEdited, note.Code);
                Assert.Contains("&original", note.Message);
                Assert.Equal("1:7", note.Location);
            });
    }

    [Fact]
    public void LargeSequenceKeepsEditedNodesAndAliasesWhenReachingLaterItems() {
        string input = "- &base {name: original}\n" + string.Concat(Enumerable.Repeat("- other\n", 300)) + "- *base\n";
        using var document = YamlDocument.Parse(input);
        var sequence = document.Root!.AsSequence();
        var first = sequence[0].AsMapping();
        first["name"] = "changed";
        Assert.Equal(input.Replace("original", "changed"), document.ToString());
        var alias = Assert.IsType<YamlAlias>(sequence[301]);
        Assert.Same(first, alias.Target);
        Assert.Same(first, sequence[0]);
        sequence.Insert(0, "before");
        sequence.RemoveAt(2);
        Assert.Same(first, sequence[1]);
        Assert.Same(alias, sequence[301]);
        using var saved = YamlDocument.Parse(document.ToString());
        var items = saved.Root!.AsSequence();
        Assert.Equal(302, items.Count);
        Assert.Same(items[1], Assert.IsType<YamlAlias>(items[301]).Target);
        Assert.Equal("changed", items[1].AsMapping()["name"].AsString());
    }

    [Fact]
    public void EqualValuesKeepTheirSourceSpelling() {
        YamlDocument document = YamlDocument.Parse("debug: TRUE\nport: 0x1F\nname: 'web'\n");
        YamlMapping root = document.Root!.AsMapping();
        root["debug"] = true;
        root["port"] = 31;
        root["name"] = "web";
        Assert.Equal("debug: TRUE\nport: 0x1F\nname: 'web'\n", document.ToString());
        root["port"] = 8080;
        Assert.Equal("debug: TRUE\nport: 8080\nname: 'web'\n", document.ToString());
    }

    [Fact]
    public void ScalarValueVerbsKeepEqualSpellingsAndRewriteChangedValues() {
        YamlDocument document = YamlDocument.Parse("debug: TRUE\nport: 0x1F\nratio: 1.0\nname: 'web'\n");
        YamlMapping root = document.Root!.AsMapping();
        root["debug"].AsScalar().Value(true);
        root["port"].AsScalar().Value(31);
        root["name"].AsScalar().Value("web");
        Assert.Equal("debug: TRUE\nport: 0x1F\nratio: 1.0\nname: 'web'\n", document.ToString());

        root["debug"].AsScalar().Value(false);
        YamlScalar port = root["port"].AsScalar();
        Assert.Same(port, port.Value(8080));
        root["ratio"].AsScalar().Value(0.5);
        root["name"].AsScalar().Value("api", YamlStyle.DoubleQuoted);
        Assert.Equal("debug: false\nport: 8080\nratio: 0.5\nname: \"api\"\n", document.ToString());
    }

    // Tools that point users at a node (validation messages, editors) read its loaded line and whether edits changed it.
    [Fact]
    public void NodesReportTheirLoadedPositionAndWhetherEditingChangedThem() {
        YamlDocument document = YamlDocument.Parse("spec:\n  replicas: 1\n  image: web\n");
        YamlNode replicas = document.Select("spec.replicas")!, image = document.Select("spec.image")!, spec = document.Select("spec")!;
        Assert.Equal((2, 13), (replicas.Start.Line, replicas.Start.Column));
        Assert.False(document.Root!.IsModified);

        document.Set("spec.replicas", 3);
        Assert.True(replicas.IsModified);
        Assert.Equal(0, replicas.Start.Line);
        Assert.True(spec.IsModified);
        Assert.True(document.Root!.IsModified);
        Assert.False(image.IsModified);
        Assert.Equal((3, 10), (image.Start.Line, image.Start.Column));
        Assert.True(spec.AsMapping().Add("paused", false).IsModified);
    }

    [Fact]
    public void ChangedStringsKeepTheirStyleWhenItFitsAndAreQuotedWhenAmbiguous() {
        YamlDocument document = YamlDocument.Parse("a: plain # note\nb: \"double\"\nc: |\n  line\n");
        YamlMapping root = document.Root!.AsMapping();
        root["a"] = "yes";
        root["b"] = "other";
        root["c"] = "one\ntwo\n";
        Assert.Equal("a: \"yes\" # note\nb: \"other\"\nc: |\n  one\n  two\n", document.ToString());
    }

    [Fact]
    public void NewEntriesFollowTheDocumentsIndentationAndSequenceStyle() {
        YamlDocument document = YamlDocument.Parse("spec:\n    containers:\n      - name: web\n");
        YamlMapping spec = document.Select("spec")!.AsMapping();
        spec.Add("volumes", new YamlSequence { new YamlMapping { { "name", "data" } } });
        spec.Add("selector", new YamlMapping { { "app", "web" } });
        Assert.Equal(
            "spec:\n    containers:\n      - name: web\n    volumes:\n      - name: data\n    selector:\n        app: web\n",
            document.ToString());
    }

    [Fact]
    public void RemovingAnEntryTakesItsCommentsAndLeavesNeighborsAlone() {
        YamlDocument document = YamlDocument.Parse("a: 1 # about a\n\n# about b\nb: 2 # trailing b\n# about c\nc: 3\n");
        document.Root!.AsMapping().Remove("b");
        Assert.Equal("a: 1 # about a\n# about c\nc: 3\n", document.ToString());
    }

    [Fact]
    public void RemovingAnEntryKeepsACommentBlockThatABlankLineSeparatesFromIt() {
        // The shape of Helm values: a commented-out example under one key, then the next key's own note.
        const string yaml = "affinity: {}\n#   nodeAffinity:\n#     required: true\n\n# Annotations to be added to pods\npodAnnotations:\n  # Fix for slow upgrades\n  safe-to-evict: \"true\"\n\n# Extra labels\npodLabels: {}\n";
        YamlDocument document = YamlDocument.Parse(yaml);
        document.Root!.AsMapping().Remove("podAnnotations");
        Assert.Equal("affinity: {}\n#   nodeAffinity:\n#     required: true\n\n# Extra labels\npodLabels: {}\n", document.ToString());
    }

    // Removing the last entry of a text without a final line break leaves the text ending at the previous entry's
    // break; whatever is written after it starts on that line instead of below a blank one.
    [Theory]
    [InlineData("a: 1\nb: 2", "a: 1\nc: 3\n", "a: 1\n")]
    [InlineData("a: 1\nb: 2\n", "a: 1\nc: 3\n", "a: 1\n")]
    [InlineData("a: 1\r\nb: 2", "a: 1\r\nc: 3\r\n", "a: 1\r\n")]
    [InlineData("x: 0\n---\na: 1\nb: 2", "x: 0\n---\na: 1\nc: 3\n", "x: 0\n---\na: 1\n")]
    public void RemovingTheLastEntryBeforeTheEndOfTheTextLeavesNoBlankLine(string yaml, string replaced, string removed) {
        YamlDocument document = YamlDocument.Parse(yaml);
        Assert.Equal(yaml, document.ToString());
        YamlMapping root = document.Documents[document.Documents.Count - 1].Root!.AsMapping();
        root.Remove("b");
        Assert.Equal(removed, document.ToString());
        root.Add("c", 3);
        Assert.Equal(replaced, document.ToString());

        document = YamlDocument.Parse(yaml);
        document.Documents[document.Documents.Count - 1].Root!.AsMapping().Remove("b");
        document.Documents[document.Documents.Count - 1].TrailingComment("end");
        document.AddDocument(new YamlSequence { 1 });
        string nl = yaml.Contains("\r\n") ? "\r\n" : "\n";
        Assert.Equal(removed + "# end" + nl + "---" + nl + "- 1" + nl, document.ToString());

        YamlDocument nested = YamlDocument.Parse("x:\n  - 1\n  - 2");
        nested.Remove("x[1]");
        nested.Add("x", 3);
        Assert.Equal("x:\n  - 1\n  - 3\n", nested.ToString());
    }

    [Fact]
    public void PathSetCreatesMissingMappingsAndAddAppendsToSequences() {
        using YamlDocument document = YamlDocument.Create();
        document.Set("metadata.name", "web");
        document.Set("spec.replicas", 3);
        document.Add("spec.ports", 80);
        document.Add("spec.ports", 443);
        document.Set("spec.ports[2]", 8080);
        Assert.Equal("metadata:\n  name: web\nspec:\n  replicas: 3\n  ports:\n  - 80\n  - 443\n  - 8080\n", document.ToString());
        Assert.True(document.Remove("spec.ports[0]"));
        Assert.False(document.Remove("spec.missing"));
        Assert.Throws<InvalidOperationException>(() => document.Set("metadata.name.first", "x"));
        Assert.Throws<InvalidOperationException>(() => document.Remove("metadata.name.first"));
        Assert.Equal("$[1].spec.ports[1]", YamlDocument.Parse("a: 1\n---\nspec:\n  ports: [1, 2]\n").Select("$[1].spec.ports[1]")!.GetPath());
    }

    [Fact]
    public void ChainedMutatorsSetCommentsAndBlankLines() {
        YamlDocument document = YamlDocument.Parse("image: nginx\n");
        YamlMapping root = document.Root!.AsMapping();
        root.Add("tag", "1.25").TrailingComment("pinned by CI").LeadingComment("Release").SpaceBefore(true);
        Assert.Equal("image: nginx\n\n# Release\ntag: '1.25' # pinned by CI\n", document.ToString());
    }

    [Fact]
    public void DocumentHeaderAndFooterAreEditable() {
        YamlDocument document = YamlDocument.Parse("# old license\n\na: 1\n# old footer\n");
        document.Documents[0].LeadingComment("SPDX-License-Identifier: MIT").TrailingComment(null);
        Assert.Equal("# SPDX-License-Identifier: MIT\n\na: 1\n", document.ToString());
    }

    [Fact]
    public void RenamingAnAnchorRenamesItsAliasesAndRemovingAnAliasedNodeFails() {
        YamlDocument document = YamlDocument.Parse("base: &defaults\n  timeout: 30\nprod:\n  <<: *defaults\n");
        document.Select("base")!.Anchor("common");
        Assert.Equal("base: &common\n  timeout: 30\nprod:\n  <<: *common\n", document.ToString());
        Assert.Throws<InvalidOperationException>(() => document.Root!.AsMapping().Remove("base"));
    }

    [Fact]
    public void EditingAnAliasedNodeRecordsOneDiagnostic() {
        YamlDocument document = YamlDocument.Parse("base: &b\n  timeout: 30\nprod: *b\n");
        document.Select("prod")!.AsMapping()["timeout"] = 60;
        document.Select("prod")!.AsMapping()["retries"] = 2;
        OfficeDiagnostic diagnostic = Assert.Single(document.Diagnostics);
        Assert.Equal(OfficeDiagnosticCodes.YamlAliasedNodeEdited, diagnostic.Code);
        Assert.Equal("base: &b\n  timeout: 60\n  retries: 2\nprod: *b\n", document.ToString());
    }

    [Fact]
    public void SharedEditLocationsFollowSourceAnchorsAcrossLineEndings() {
        using var document = YamlDocument.Parse("# header\r\nfirst: &a {key: 1}\nsecond: &b {key: 2}\rrefs: [*b, *a]\n");
        document.Select("first")!.AsMapping()["key"] = 3;
        document.Select("second")!.AsMapping()["key"] = 4;
        document.Select("first")!.AsMapping()["key"] = 5;
        document.Select("second")!.AsMapping()["key"] = 6;
        Assert.Equal(new[] { "2:8", "3:9" }, document.Diagnostics.Select(d => d.Location));
    }

    [Fact]
    public void LineEndingsFollowTheSource() {
        YamlDocument document = YamlDocument.Parse("a: 1\r\nb:\r\n  c: 2\r\n");
        document.Select("b")!.AsMapping().Add("d", new YamlSequence { "x" });
        Assert.Equal("a: 1\r\nb:\r\n  c: 2\r\n  d:\r\n  - x\r\n", document.ToString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AliasMovedToAnotherCollectionKeepsItsTarget(bool sameDocument) {
        YamlMapping root = YamlDocument.Parse("base: &a 1\nref: *a\nitems: []\n").Root!.AsMapping();
        YamlNode anchored = root["base"];
        var alias = (YamlAlias)root["ref"];
        root.Remove("ref");

        if (sameDocument) root["items"].AsSequence().Add(alias);
        else new YamlSequence().Add(alias);

        Assert.Same(anchored, alias.Target);
        Assert.Equal("a", alias.Name);
    }

    [Fact]
    public void SubtreeWithItsOwnAnchorAndAliasMovesToAnotherDocument() {
        YamlMapping source = YamlDocument.Parse("part:\n  base: &a 1\n  ref: *a\n").Root!.AsMapping();
        YamlNode part = source["part"];
        source.Remove("part");
        YamlDocument target = YamlDocument.Parse("items: 1\n");

        target.Root!.AsMapping().Add("part", part);

        YamlMapping moved = YamlDocument.Parse(target.ToString()).Root!.AsMapping()["part"].AsMapping();
        Assert.Same(moved["base"], ((YamlAlias)moved["ref"]).Target);
    }

    [Fact]
    public void KeyAndValueWithTheSameAnchorAreRefused() {
        YamlDocument target = YamlDocument.Parse("old: &a key\nkept: 1\n");
        YamlMapping root = target.Root!.AsMapping();
        YamlNode key = root["old"];
        root.Remove("old");
        YamlMapping source = YamlDocument.Parse("old: &a value\n").Root!.AsMapping();
        YamlNode value = source["old"];
        source.Remove("old");
        string before = target.ToString();

        Assert.Throws<ArgumentException>(() => root.Add(key, value));

        Assert.Equal(before, target.ToString());
    }

    [Fact]
    public void RefusedNodeLeavesTheDocumentAndTheNodeUnchanged() {
        const string text = "base: &a 1\nitems: [x]\n";
        YamlDocument target = YamlDocument.Parse(text);
        YamlMapping root = target.Root!.AsMapping();
        YamlMapping source = YamlDocument.Parse("base: &a 1\nref: *a\n").Root!.AsMapping();
        YamlNode alias = source["ref"];
        source.Remove("ref");

        Assert.Throws<ArgumentException>(() => root.Add("ref", alias));
        Assert.Throws<ArgumentException>(() => root["items"].AsSequence().Add(alias));
        Assert.Throws<ArgumentException>(() => root.Set("items", alias));

        Assert.Equal(text, target.ToString());
        source.Add("again", alias);
        Assert.Same(source["base"], ((YamlAlias)source["again"]).Target);
    }

    [Fact]
    public void ScalarMovedToANewCollectionKeepsTheSchemaItWasLoadedWith() {
        YamlMapping root = YamlDocument.Parse("%YAML 1.1\n---\nflag: yes\n").Root!.AsMapping();
        YamlNode flag = root["flag"];
        Assert.Equal(YamlScalarKind.Boolean, flag.AsScalar().Kind);

        root.Remove("flag");
        var detached = new YamlSequence();
        detached.Add(flag);

        Assert.Equal(YamlScalarKind.Boolean, flag.AsScalar().Kind);

        YamlDocument.Parse("items: []\n").Root!.AsMapping().Set("moved", detached);

        Assert.Equal(YamlScalarKind.String, flag.AsScalar().Kind);

        detached.RemoveAt(0);
        new YamlSequence().Add(flag);

        Assert.Equal(YamlScalarKind.String, flag.AsScalar().Kind);
    }
}
