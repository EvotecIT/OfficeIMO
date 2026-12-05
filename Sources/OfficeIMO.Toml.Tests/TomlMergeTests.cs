using System.Globalization;
using System.Text;
using OfficeIMO.Toml.Tests.Conformance;
using Xunit;

namespace OfficeIMO.Toml.Tests;

// Merges are judged by the saved text (only the overlay's changes appear, the base's comments and layout stay) and by
// reloading it: the saved text must hold exactly the data the merged model holds.
public class TomlMergeTests {
    [Fact]
    public void LayeringAPyprojectChangesOnlyWhatTheOverlaySets() {
        const string Base = "# Project settings\n[project]\nname = \"demo\"\nversion = \"1.0.0\" # bumped by CI\ndependencies = [\n  \"httpx>=0.27\",\n  \"rich\",\n]\n\n[tool.ruff]\nline-length = 88\n";
        const string Overlay = "[project]\nversion = \"1.1.0\"\ndependencies = [\"httpx>=0.27\", \"rich>=13\"]\n\n[tool.ruff]\nline-length = 100\n\n[tool.ruff.lint]\nselect = [\"E\", \"F\"] # errors only\n";
        (string saved, OfficeEditReport report) = Merge(Base, Overlay);

        Assert.Equal("# Project settings\n[project]\nname = \"demo\"\nversion = \"1.1.0\" # bumped by CI\ndependencies = [\n  \"httpx>=0.27\",\n  \"rich>=13\",\n]\n\n[tool.ruff]\nline-length = 100\n\n[tool.ruff.lint]\nselect = [\"E\", \"F\"] # errors only\n", saved);
        Assert.Equal(new[] { "tool.ruff.lint" }, report.Added);
        Assert.Equal(new[] { "project.version", "project.dependencies", "tool.ruff.line-length" }, report.Replaced);
        Assert.Empty(report.Diagnostics);
    }

    [Fact]
    public void MergeByKeyUpdatesMatchingLockFilePackagesAndAppendsNewOnes() {
        const string Base = "version = 1\n\n[[package]]\nname = \"anyio\"\nversion = \"4.3.0\"\n\n[[package]]\nname = \"idna\"\nversion = \"3.6\"\n";
        const string Overlay = "[[package]]\nname = \"idna\"\nversion = \"3.7\"\n\n[[package]]\nname = \"sniffio\"\nversion = \"1.3.1\"\n";
        (string saved, OfficeEditReport report) = Merge(Base, Overlay, OfficeListMerge.MergeByKey("name"));

        Assert.Equal("version = 1\n\n[[package]]\nname = \"anyio\"\nversion = \"4.3.0\"\n\n[[package]]\nname = \"idna\"\nversion = \"3.7\"\n\n[[package]]\nname = \"sniffio\"\nversion = \"1.3.1\"\n", saved);
        Assert.Equal(new[] { "package[2]" }, report.Added);
        Assert.Equal(new[] { "package[1].version" }, report.Replaced);
    }

    [Fact]
    public void MergeByKeyReplacesArraysWhoseItemsHaveNoKey() {
        const string Base = "[[package]]\nname = \"a\"\nfeatures = [\"std\"]\n";
        const string Overlay = "[[package]]\nname = \"a\"\nfeatures = [\"std\", \"serde\"]\n";
        (string saved, _) = Merge(Base, Overlay, OfficeListMerge.MergeByKey("name"));
        Assert.Equal("[[package]]\nname = \"a\"\nfeatures = [\"std\", \"serde\"]\n", saved);
    }

    [Theory]
    [InlineData("p = [1]\n", "p = []\n")]
    [InlineData("[[p]]\nname = \"a\"\n", "p = []\n")]
    public void MergeByKeyReplacesWithAnEmptyOverlayArray(string baseText, string overlayText) {
        (string saved, OfficeEditReport report) = Merge(baseText, overlayText, OfficeListMerge.MergeByKey("name"));
        Assert.Equal("p = []\n", saved);
        Assert.Equal(new[] { "p" }, report.Replaced);
    }

    [Fact]
    public void AppendAddsOverlayItemsAfterTheBaseItems() {
        const string Base = "plugins = [\"a\"]\n\n[[server]]\nhost = \"one\"\n";
        const string Overlay = "plugins = [\"b\"]\n\n[[server]]\nhost = \"two\"\n";
        (string saved, OfficeEditReport report) = Merge(Base, Overlay, OfficeListMerge.Append);
        Assert.Equal("plugins = [\"a\", \"b\"]\n\n[[server]]\nhost = \"one\"\n\n[[server]]\nhost = \"two\"\n", saved);
        Assert.Equal(new[] { "plugins[1]", "server[1]" }, report.Added);
    }

    [Fact]
    public void AKindConflictKeepsTheOverlayValueAndIsReported() {
        const string Base = "title = \"x\"\nlog = \"info\" # level\n\n[server]\nport = 80\n";
        const string Overlay = "[log]\nlevel = \"debug\"\n\n[server]\nport = [80, 443]\n";
        (string saved, OfficeEditReport report) = Merge(Base, Overlay);
        Assert.Equal("title = \"x\"\n\n[server]\nport = [80, 443]\n\n[log]\nlevel = \"debug\"\n", saved);
        Assert.Equal(new[] { "log", "server.port" }, report.Replaced);
        Assert.Equal(new[] { OfficeDiagnosticCodes.TomlMergeKindConflict, OfficeDiagnosticCodes.TomlMergeKindConflict }, report.Diagnostics.Select(d => d.Code));
        Assert.Equal("2:7", report.Diagnostics[0].Location);
    }

    [Fact]
    public void OverlayTablesMergeIntoInlineTablesAsInlineSyntax() {
        const string Base = "[dependencies]\nserde = { version = \"1\" }\n";
        const string Overlay = "[dependencies.serde]\nfeatures = [\"derive\"]\n\n[[dependencies.serde.patch]]\nurl = \"x\"\n";
        (string saved, OfficeEditReport report) = Merge(Base, Overlay);
        Assert.Equal("[dependencies]\nserde = { version = \"1\", features = [\"derive\"], patch = [{ url = \"x\" }] }\n", saved);
        Assert.Equal(new[] { "dependencies.serde.features", "dependencies.serde.patch" }, report.Added);
    }

    [Fact]
    public void DottedKeyTablesStayDottedKeys() {
        const string Base = "[project]\nname = \"demo\"\nurls.home = \"https://example.com\"\n\n[tool.other]\nx = 1\n";
        const string Overlay = "[project]\nurls.docs = \"https://docs.example.com\"\nscripts.demo = \"demo:main\"\n";
        (string saved, _) = Merge(Base, Overlay);
        Assert.Equal("[project]\nname = \"demo\"\nurls.home = \"https://example.com\"\nurls.docs = \"https://docs.example.com\"\nscripts.demo = \"demo:main\"\n\n[tool.other]\nx = 1\n", saved);
    }

    [Theory]
    [InlineData("a.b = 1\n[x]\ny = 1\n", "[a.c]\nd = 2\n")]
    [InlineData("a.b = 1\n", "[[a.list]]\nn = 1\n")]
    [InlineData("[t]\nk = { x = 1 }\n", "[t.k.deep]\nv = 1\n[[t.k.items]]\nn = 1\n")]
    [InlineData("[[p]]\nn = 1\n[p.sub]\nv = 1\n[[p]]\nn = 2\n", "[[p]]\nn = 1\n[p.sub]\nw = 2\n[[p]]\nn = 3\n[p.sub]\nv = 9\n")]
    [InlineData("[[p]]\nn = 1\n[[p]]\nn = 2\n", "p = []\n")]
    [InlineData("[[p]]\nn = 1\n", "p = [1, 2]\n")]
    [InlineData("p = [{ n = 1 }]\n", "[[p]]\nn = 2\nm.x = 3\n")]
    [InlineData("[a]\nb.c = 1\nb.d = 2\n[[q]]\nr = 1\n", "[a]\nb = {}\n[[q]]\nr = 1\ns.t = 2\n")]
    [InlineData("v = 1\n[a]\n", "v = { x = 1 }\na = 3\n[z]\nw.x.y = 1\n[z.w.q]\nr = 1\n")]
    [InlineData("x = [[1, 2], [3]]\n", "x = [[1, 9], { a = 1 }, \"s\"]\n")]
    [InlineData("a.x = 1\n", "b = 3\n[a.child]\ny = 2\n")]
    public void TheSavedTextReloadsToTheMergedData(string baseText, string overlayText) {
        foreach (OfficeListMerge mode in new[] { OfficeListMerge.Replace, OfficeListMerge.Append, OfficeListMerge.MergeByKey("n") }) {
            using TomlDocument doc = TomlDocument.Parse(baseText);
            using TomlDocument overlay = TomlDocument.Parse(overlayText);
            doc.Merge(overlay, new TomlMergeOptions { Lists = mode });
            string saved = doc.ToString();
            using TomlDocument reloaded = TomlDocument.Parse(saved);
            AssertSameData(doc.Root, reloaded.Root, "$");
        }
    }

    [Fact]
    public void MergingAnyCorpusFileOntoItselfChangesNothing() {
        foreach (TomlCorpusFile file in TomlCorpus.Load()) {
            using TomlDocument doc = TomlDocument.Load(new MemoryStream(file.Bytes));
            using TomlDocument overlay = TomlDocument.Load(new MemoryStream(file.Bytes));
            OfficeEditReport report = doc.Merge(overlay, new TomlMergeOptions { Lists = OfficeListMerge.MergeByKey("name") });
            var output = new MemoryStream();
            doc.Save(output);
            Assert.True(file.Bytes.SequenceEqual(output.ToArray()), file.Path);
            Assert.Empty(report.Added);
            Assert.Empty(report.Replaced);
        }
    }

    private static (string Saved, OfficeEditReport Report) Merge(string baseText, string overlayText, OfficeListMerge? arrays = null) {
        using TomlDocument doc = TomlDocument.Parse(baseText);
        using TomlDocument overlay = TomlDocument.Parse(overlayText);
        OfficeEditReport report = doc.Merge(overlay, new TomlMergeOptions { Lists = arrays ?? OfficeListMerge.Replace });
        string saved = doc.ToString();
        using TomlDocument reloaded = TomlDocument.Parse(saved);
        AssertSameData(doc.Root, reloaded.Root, "$");
        return (saved, report);
    }

    /// <summary>Asserts two nodes hold the same data whatever their syntax: arrays of tables and array values read alike.</summary>
    private static void AssertSameData(TomlNode expected, TomlNode actual, string path) {
        switch (expected) {
            case TomlValue value:
                TomlValue other = Assert.IsType<TomlValue>(actual);
                Assert.True(value.Kind == other.Kind && value.Value.Equals(other.Value), path + ": " + value.Kind + " " + value.Value + " vs " + other.Kind + " " + other.Value);
                break;
            case TomlTable table:
                TomlTable otherTable = Assert.IsType<TomlTable>(actual);
                Assert.Equal(table.Keys.OrderBy(k => k, StringComparer.Ordinal), otherTable.Keys.OrderBy(k => k, StringComparer.Ordinal));
                foreach (KeyValuePair<string, TomlNode> entry in table) AssertSameData(entry.Value, otherTable[entry.Key], path + "." + entry.Key);
                break;
            default:
                List<TomlNode> items = Items(expected), otherItems = Items(actual);
                Assert.True(items.Count == otherItems.Count, path + ": " + items.Count + " items vs " + otherItems.Count);
                for (int i = 0; i < items.Count; i++) AssertSameData(items[i], otherItems[i], path + "[" + i + "]");
                break;
        }
    }

    private static List<TomlNode> Items(TomlNode node) => node switch {
        TomlArray array => array.ToList(),
        TomlTableArray tables => tables.Cast<TomlNode>().ToList(),
        _ => throw new Xunit.Sdk.XunitException("Expected an array but found " + node.Kind + ".")
    };
}
