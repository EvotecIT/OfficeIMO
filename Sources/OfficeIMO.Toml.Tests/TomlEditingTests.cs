using Xunit;

namespace OfficeIMO.Toml.Tests;

// Edit rules the oracle cannot check: what text a save writes for each kind of change.
public class TomlEditingTests {
    // Tables past a few entries look keys up in an index that loading fills and grows, and that additions, removals and
    // renames must keep in step.
    [Fact]
    public void WideTablesFindTheirKeysThroughLoadingAndEditing() {
        var keys = Enumerable.Range(0, 400).Select(i => "key" + i).ToList();
        string input = string.Concat(keys.Select(key => key + " = \"" + key + "\"\n"));
        Assert.Equal(TomlErrorCodes.DuplicateKey, Assert.Throws<TomlException>(() => TomlDocument.Parse(input + "key7 = 1\n")).Code);

        using var document = TomlDocument.Parse(input);
        for (int i = 400; i < 1000; i++) {
            keys.Add("key" + i);
            document.Root.Add("key" + i, "key" + i);
        }
        Check();
        document.Root.Remove("key3");
        keys.Remove("key3");
        document.Root.RenameKey("key5", "key3");
        keys[keys.IndexOf("key5")] = "key3";
        document.Root["key3"].AsValue().Value("key3");
        document.Root.Add("key5", "key5");
        keys.Add("key5");
        Check();

        void Check() {
            Assert.Equal(keys, document.Root.Keys);
            Assert.All(keys, key => Assert.Equal(key, document.Root[key].AsValue().Value));
            Assert.False(document.Root.ContainsKey("key1000"));
            Assert.Throws<ArgumentException>(() => document.Root.Add(keys[keys.Count - 1], 1));
        }
    }

    [Fact]
    public void ReadingAndEditingNestedScalarsKeepsTypedAndRawReadsInSync() {
        const string input = "[[package]]\nconfig = { ports = [0x50, 8_080] } # keep\n";
        using var document = TomlDocument.Parse(input);
        TomlArray ports = document.Select("package[0].config.ports")!.AsArray();
        Assert.Equal(80L, ports[0].AsValue().Value);
        Assert.Equal(new[] { 80, 8080 }, TomlSerializer.Deserialize<int[]>(ports));
        Assert.Equal(input, document.ToString());

        ports[1].AsValue().Value(443);
        Assert.Equal(new[] { 80, 443 }, TomlSerializer.Deserialize<int[]>(ports));
        Assert.Equal(input.Replace("8_080", "443"), document.ToString());
    }

    [Theory]
    [InlineData("2000-01-01T00:00:00+15:00")]
    [InlineData("0001-01-01T00:00:00+01:00")]
    [InlineData("9999-12-31T23:59:60Z")]
    [InlineData("0000-02-29T10:20:30Z")]
    public void ClrDateTimeConversionReturnsFalseForUnrepresentableNativeDates(string spelling) {
        string source = "date = " + spelling;
        using TomlDocument document = TomlDocument.Parse(source);
        TomlNode date = document.Select("date")!;

        Assert.True(date.TryGetValue<TomlDateTime>(out TomlDateTime native));
        Assert.Equal(spelling, native.ToString());
        Assert.False(date.TryGetValue<DateTimeOffset>(out _));
        Assert.False(date.TryGetValue<DateTime>(out _));
        Assert.Equal(source, document.ToString());
    }

    [Fact]
    public void ChangingAnExistingDateRejectsAnUninitializedTomlValue() {
        const string source = "date = 2024-02-29";
        using TomlDocument document = TomlDocument.Parse(source);

        Assert.Throws<ArgumentException>(() => document.Set("date", default(TomlDateTime)));

        Assert.Equal(TomlDateTime.FromDate(2024, 2, 29), document.Select("date")!.GetValue<TomlDateTime>());
        Assert.Equal(source, document.ToString());
    }

    private static string Edit(string toml, Action<TomlDocument> edit) {
        using TomlDocument doc = TomlDocument.Parse(toml);
        edit(doc);
        string saved = doc.ToString();
        TomlDocument.Parse(saved);
        return saved;
    }

    [Theory]
    [InlineData("n = 1_000\n", 1000L)]
    [InlineData("n = 0xFF\n", 255L)]
    [InlineData("f = 1e3\n", 1000.0)]
    [InlineData("s = 'x'\n", "x")]
    [InlineData("d = 1979-05-27 07:32:00Z\n", null)]
    public void AssigningAnEqualValueKeepsTheSpelling(string toml, object? value) {
        string key = toml.Substring(0, 1);
        Assert.Equal(toml, Edit(toml, doc => {
            TomlValue node = doc.Root[key].AsValue();
            node.Value(value ?? node.Value);
        }));
    }

    [Theory]
    [InlineData("n = 0xff # mask\n", 4096L, "n = 0x1000 # mask\n")]
    [InlineData("n = 0o755\n", 8L, "n = 0o10\n")]
    [InlineData("n = 0xFF\n", -1L, "n = -1\n")]
    [InlineData("s = 'path'\n", "other", "s = 'other'\n")]
    [InlineData("s = 'path'\n", "it's", "s = \"it's\"\n")]
    [InlineData("s = \"\"\"\na\"\"\"\n", "b\nc", "s = \"\"\"\nb\nc\"\"\"\n")]
    [InlineData("d = 1979-05-27 07:32:00Z\n", "2001-02-03", "d = 2001-02-03 07:32:00Z\n")]
    [InlineData("f = 1.5\n", double.NaN, "f = nan\n")]
    public void AChangedValueKeepsItsStyleWhenTheStyleCanHoldIt(string toml, object value, string expected) {
        if (value is "2001-02-03") value = new DateTimeOffset(2001, 2, 3, 7, 32, 0, TimeSpan.Zero);
        Assert.Equal(expected, Edit(toml, doc => doc.Root[doc.Root.Keys.First()].AsValue().Value(value)));
    }

    [Fact]
    public void NewStringsFollowTheQuotingOfTheirSiblings() {
        Assert.Equal("a = 'x'\nb = 'y'\nc = 'z'\n", Edit("a = 'x'\nb = 'y'\n", doc => doc.Root.Add("c", "z")));
        Assert.Equal("a = [\"x\", \"y\"]\n", Edit("a = [\"x\"]\n", doc => doc.Root["a"].AsArray().Add("y")));
    }

    [Fact]
    public void NewLinesUseTheDocumentLineEndings() {
        Assert.Equal("a = 1\r\nb = 2\r\n[t]\r\nx = 1\r\ny = 2\r\n",
            Edit("a = 1\r\n[t]\r\nx = 1\r\n", doc => {
                doc.Root.Add("b", 2);
                doc.Root["t"].AsTable().Add("y", 2);
            }));
    }

    [Fact]
    public void RemovingAKeyRemovesTheCommentLinesDirectlyAboveIt() {
        Assert.Equal("# keep\n\na = 1\n", Edit("# keep\n\na = 1\n# about b\nb = 2 # trailing\n", doc => doc.Root.Remove("b")));
    }

    // A table that has text only through its dotted keys or deeper headers disappears with its last key, in the model
    // as in the saved text (found by the large corpus: `repository.workspace = true` in Cargo manifests).
    [Theory]
    [InlineData("[package]\nname = \"a\"\nrepository.workspace = true\n", "package.repository.workspace", "package.repository", "[package]\nname = \"a\"\n")]
    [InlineData("[a.b]\nx = 1\n", "a.b", "a", "")]
    public void RemovingTheLastKeyOfATableWithoutTextRemovesTheTable(string toml, string path, string emptied, string expected) {
        Assert.Equal(expected, Edit(toml, doc => {
            Assert.True(doc.Remove(path));
            Assert.Null(doc.Select(emptied));
        }));
    }

    // Removing the last line of a file without a final line break must not leave an empty line for added text to follow.
    [Theory]
    [InlineData("a = 1\nb = 2", false, "a = 1")]
    [InlineData("a = 1\r\nb = 2", false, "a = 1")]
    [InlineData("a = 1\nb = 2", true, "a = 1\n\n[t]\nk = 1\n")]
    public void RemovingTheLastLineOfAFileWithoutAFinalBreakTakesTheBreakBeforeIt(string toml, bool addTable, string expected) {
        Assert.Equal(expected, Edit(toml, doc => {
            doc.Remove("b");
            if (addTable) doc.Root.AddTable("t").Add("k", 1);
        }));
    }

    [Fact]
    public void RemovingATableRemovesItsSubTablesWhereverTheyAre() {
        string toml = "[a]\nx = 1\n\n[b]\ny = 2\n\n[a.c]\nz = 3\n";
        Assert.Equal("[b]\ny = 2\n", Edit(toml, doc => doc.Remove("a")));
    }

    [Fact]
    public void AddingToAnImplicitTableGivesItAHeaderBeforeItsSubTables() {
        Assert.Equal("[a]\nx = 1\n\n[a.b]\ny = 2\n", Edit("[a.b]\ny = 2\n", doc => doc.Root["a"].AsTable().Add("x", 1)));
    }

    [Fact]
    public void AddingToADottedTableWritesADottedKeyNextToItsSiblings() {
        Assert.Equal("site.name = 'x'\nsite.url = 'u'\nother = 1\n", Edit("site.name = 'x'\nother = 1\n", doc => doc.Root["site"].AsTable().Add("url", "u")));
    }

    [Theory]
    [InlineData("a = [1, 2]\n", "a = [1, 2, 3]\n")]
    [InlineData("a = [1, 2,]\n", "a = [1, 2, 3,]\n")]
    [InlineData("a = []\n", "a = [3]\n")]
    [InlineData("a = [\n  1,\n  2,\n]\n", "a = [\n  1,\n  2,\n  3,\n]\n")]
    [InlineData("a = [\n  1,\n  2  # two\n]\n", "a = [\n  1,\n  2,  # two\n  3\n]\n")]
    public void AppendedArrayItemsFollowTheArrayLayout(string toml, string expected) {
        Assert.Equal(expected, Edit(toml, doc => doc.Root["a"].AsArray().Add(3)));
    }

    [Theory]
    [InlineData("a = [1, 2, 3]\n", 0, "a = [2, 3]\n")]
    [InlineData("a = [1, 2, 3]\n", 2, "a = [1, 2]\n")]
    [InlineData("a = [\n  1, # one\n  2, # two\n]\n", 1, "a = [\n  1, # one\n]\n")]
    [InlineData("a = [\n  1, # one\n  2, # two\n]\n", 0, "a = [\n  2, # two\n]\n")]
    public void RemovedArrayItemsTakeOneSeparatorWithThem(string toml, int index, string expected) {
        Assert.Equal(expected, Edit(toml, doc => doc.Root["a"].AsArray().RemoveAt(index)));
    }

    [Fact]
    public void InlineTablesAreEditedInsideTheirBraces() {
        Assert.Equal("p = { x = 1, y = 2, z = 3 }\n", Edit("p = { x = 1, y = 2 }\n", doc => doc.Root["p"].AsTable().Add("z", 3)));
        Assert.Equal("p = { y = 2 }\n", Edit("p = { x = 1, y = 2 }\n", doc => doc.Root["p"].AsTable().Remove("x")));
        Assert.Equal("p = { k = \"v\" }\n", Edit("p = {}\n", doc => doc.Root["p"].AsTable().Add("k", "v")));
        Assert.Equal("p = { a.x = 1, a.y = 2 }\n", Edit("p = { a.x = 1 }\n", doc => doc.Root["p"].AsTable()["a"].AsTable().Add("y", 2)));
    }

    [Fact]
    public void NewTablesAndArraysOfTablesAreWrittenAsSections() {
        Assert.Equal("[[bin]]\nname = \"a\"\n\n[[bin]]\nname = \"b\"\n",
            Edit("[[bin]]\nname = \"a\"\n", doc => doc.Root["bin"].AsTableArray().AddTable().Add("name", "b")));
        Assert.Equal("[tool.a]\nx = 1\n\n[tool.b]\ny = 2\n\n[other]\n",
            Edit("[tool.a]\nx = 1\n\n[other]\n", doc => doc.Root["tool"].AsTable().AddTable("b").Add("y", 2)));
    }

    [Fact]
    public void ReplacingAValueWithAnotherKindWritesItInPlace() {
        Assert.Equal("v = [\"a\", \"b\"] # c\nw = 2\n", Edit("v = \"x\" # c\nw = 2\n", doc => doc.Root.Set("v", new[] { "a", "b" })));
    }

    [Fact]
    public void CommentsCanBeSetChangedAndRemoved() {
        Assert.Equal("a = 1  # one\nb = 2  # two\n", Edit("a = 1  # one\nb = 2\n", doc => doc.Root["b"].TrailingComment("two")));
        Assert.Equal("a = 1  # uno\n", Edit("a = 1  # one\n", doc => doc.Root["a"].TrailingComment("uno")));
        Assert.Equal("a = 1\n", Edit("a = 1  # one\n", doc => doc.Root["a"].TrailingComment(null)));
        Assert.Equal("[t] # table\n", Edit("[t]\n", doc => doc.Root["t"].TrailingComment("table")));
        Assert.Throws<InvalidOperationException>(() => TomlDocument.Parse("a = [1]\n").Root["a"].AsArray()[0].TrailingComment("x"));
    }

    [Fact]
    public void ANewDocumentIsWrittenWithBlankLinesBetweenSections() {
        using TomlDocument doc = TomlDocument.Create();
        doc.Root.Add("title", "Example");
        doc.Root.AddTable("owner").Add("dob", new DateTimeOffset(1979, 5, 27, 7, 32, 0, TimeSpan.FromHours(-8)));
        TomlTableArray products = doc.Root.AddTableArray("products");
        products.AddTable().Add("name", "Hammer").TrailingComment("best seller");
        products.AddTable().Add("tags", new[] { "a", "b" });
        Assert.Equal(
            "title = \"Example\"\n\n[owner]\ndob = 1979-05-27T07:32:00-08:00\n\n[[products]]\nname = \"Hammer\" # best seller\n\n[[products]]\ntags = [\"a\", \"b\"]\n",
            doc.ToString());
    }

    [Fact]
    public void LinesAddedToTheLastSubTableStayAboveANewSiblingSection() {
        using TomlDocument doc = TomlDocument.Parse("[a]\n[a.y]\nq = 1\n");
        doc.Set("a.y.k", 2);
        doc.Set("a.z.w", 3);
        Assert.Equal("[a]\n[a.y]\nq = 1\nk = 2\n[a.z]\nw = 3\n", doc.ToString());
    }

    [Fact]
    public void ARootLineStaysAboveANewSectionUnderADottedTable() {
        using TomlDocument doc = TomlDocument.Parse("a.x = 1\n");
        doc.Set("a.child.y", 2);
        doc.Set("b", 3);
        Assert.Equal("a.x = 1\nb = 3\n\n[a.child]\ny = 2\n", doc.ToString());
    }

    [Fact]
    public void ATableWithDottedKeysAndSubTableSectionsPrintsBoth() {
        using TomlDocument doc = TomlDocument.Parse("[a]\nb.c = 1\n[a.b.d]\nx = 2\n");
        Assert.Equal("[a]\nb.c = 1\n[a.b.d]\nx = 2\n", doc.Root["a"].ToString());
    }

    [Fact]
    public void PathsSelectSetAndRemove() {
        using TomlDocument doc = TomlDocument.Parse("[a]\nlist = [1, 2]\n\"dotted.key\" = 3\n[[p]]\nn = 1\n[[p]]\nn = 2\n");
        Assert.Equal(2L, doc.Select("p[1].n")!.GetValue<long>());
        Assert.Equal(3, doc.Select("a[\"dotted.key\"]")!.GetValue<int>());
        Assert.Null(doc.Select("a.missing.deeper"));
        doc.Set("a.list[0]", 10);
        doc.Set("a.list[2]", 3);
        Assert.Throws<InvalidOperationException>(() => doc.Set("a.list[4]", 5));
        doc.Set("b.c.d", "new");
        Assert.True(doc.Remove("p[0]"));
        Assert.False(doc.Remove("a.missing"));
        Assert.Equal("[a]\nlist = [10, 2, 3]\n\"dotted.key\" = 3\n[[p]]\nn = 2\n[b.c]\nd = \"new\"\n", doc.ToString());
        Assert.Throws<ArgumentException>(() => doc.Select("a..b"));
    }

    [Theory]
    [InlineData("a = 1 # c\nb = 2\n", "", "a", "x", "x = 1 # c\nb = 2\n")]
    [InlineData("srv.host = 'h'\nsrv.port = 1\n", "", "srv", "my srv", "\"my srv\".host = 'h'\n\"my srv\".port = 1\n")]
    [InlineData("[a]\nx = 1\n[a.b]\ny = 2\n[[a.c]]\nz = 3\n", "", "a", "q", "[q]\nx = 1\n[q.b]\ny = 2\n[[q.c]]\nz = 3\n")]
    [InlineData("[[p]]\nn = 1\n[[p]]\nn = 2\n[p.s]\nk = 1\n", "", "p", "r", "[[r]]\nn = 1\n[[r]]\nn = 2\n[r.s]\nk = 1\n")]
    [InlineData("[a.b]\nx = 1\n", "", "a", "c", "[c.b]\nx = 1\n")]
    [InlineData("t = { a.b = 1, c = 2 }\n", "t", "a", "z", "t = { z.b = 1, c = 2 }\n")]
    [InlineData("[s]\nk.v = 1 # kept\n", "s.k", "v", "w", "[s]\nk.w = 1 # kept\n")]
    public void RenamingAKeyRewritesEverySpellingOfIt(string toml, string table, string key, string newKey, string expected) {
        Assert.Equal(expected, Edit(toml, doc => (table.Length == 0 ? doc.Root : (TomlTable)doc.Select(table)!).RenameKey(key, newKey)));
    }

    [Fact]
    public void ARenamedKeyStaysRenamedWhenItsValueIsReplaced() {
        Assert.Equal("b = [2] # kept\nc = 3\n", Edit("a = 1 # kept\nc = 3\n", doc => {
            doc.Root.RenameKey("a", "b");
            doc.Root.Set("b", new[] { 2 });
        }));
    }

    [Fact]
    public void ARenamedKeyKeepsItsPlaceAndTracksAsModified() {
        using TomlDocument doc = TomlDocument.Parse("a = 1\nb = 2\n[t]\nx = 1\n");
        TomlNode renamed = doc.Root.RenameKey("a", "z");
        Assert.Equal(new[] { "z", "b", "t" }, doc.Root.Keys);
        Assert.Equal("z", renamed.GetPath());
        Assert.True(renamed.IsModified);
        Assert.False(doc.Root["b"].IsModified);
        Assert.Throws<KeyNotFoundException>(() => doc.Root.RenameKey("a", "y"));
        Assert.Throws<ArgumentException>(() => doc.Root.RenameKey("b", "z"));

        // A renamed key in a table removed afterwards leaves no text behind.
        ((TomlTable)doc.Root["t"]).RenameKey("x", "y");
        doc.Root.Remove("t");
        Assert.Equal("z = 1\nb = 2\n", doc.ToString());
    }

    [Fact]
    public void DescendantsWalkTheTreeInDocumentOrderWithTheirPaths() {
        using TomlDocument doc = TomlDocument.Parse("a = 1\n[t]\nx = [1, { y = 2 }]\n[[p]]\nq = 'r'\n");
        Assert.Equal(new[] { "", "a", "t", "t.x", "t.x[0]", "t.x[1]", "t.x[1].y", "p", "p[0]", "p[0].q" },
            doc.Root.Descendants().Select(node => node.GetPath()));
        Assert.All(doc.Root.Descendants(), node => Assert.Same(node, doc.Select(node.GetPath()) ?? doc.Root));
    }

    [Fact]
    public void MergeConflictsStayOnTheDocument() {
        using TomlDocument doc = TomlDocument.Parse("log = 'info'\n");
        Assert.Empty(doc.Diagnostics);
        using TomlDocument overlay = TomlDocument.Parse("[log]\nlevel = 'debug'\n");
        OfficeEditReport report = doc.Merge(overlay);
        Assert.Equal(report.Diagnostics, doc.Diagnostics);
        Assert.Equal(OfficeDiagnosticCodes.TomlMergeKindConflict, Assert.Single(doc.Diagnostics).Code);
    }
}
