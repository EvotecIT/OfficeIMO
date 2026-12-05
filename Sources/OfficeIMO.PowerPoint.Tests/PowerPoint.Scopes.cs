using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

// The scoped DSL calls the same model methods as plain C#, so both must produce the same presentation.
public partial class PowerPoint {
    private sealed record ScopeRegion(string Region, double Revenue);

    [Fact]
    public void Scope_SlidesWithTitleTextNotesAndTypedTable_MatchPlainCalls() {
        var regions = new[] { new ScopeRegion("North", 12.5), new ScopeRegion("West", 9.75) };

        using PowerPointDocument plain = PowerPointDocument.Create(ScopeTempPath());
        PowerPointSlide cover = plain.AddSlide();
        cover.AddTitle("Weekly service status");
        cover.Notes.Text = "Lead with West.";
        PowerPointSlide detail = plain.AddSlide();
        detail.AddTitle("Revenue by region");
        PowerPointTextBox box = detail.AddTextBox("Highlights");
        box.AddBullet("North leads");
        box.AddParagraph().AddText("West is recovering").Bold();
        detail.AddTable(regions, new OfficeTableOptions { Name = "Regions" });

        using PowerPointDocument scoped = PowerPointDocument.Create(ScopeTempPath(), p => p
            .Slide(s => s
                .Title("Weekly service status")
                .Notes(n => n.Text("Lead with West.")))
            .Slide(s => s
                .Title("Revenue by region")
                .TextBox("Highlights", configure: t => t
                    .Bullet("North leads")
                    .Paragraph(para => para.Text("West is recovering", r => r.Bold())))
                .Table(regions, new OfficeTableOptions { Name = "Regions" })));

        AssertSamePresentation(plain, scoped);
    }

    [Fact]
    public void Scope_TableBuilder_MatchesTableFilledByHand() {
        using PowerPointDocument plain = PowerPointDocument.Create(ScopeTempPath());
        PowerPointTable table = plain.AddSlide().AddTable(3, 2);
        table.HeaderRow = true;
        table.GetCell(0, 0).Text = "Region";
        table.GetCell(0, 1).Text = "Status";
        table.GetCell(1, 0).Text = "North";
        table.GetCell(1, 1).Text = "On track";
        table.GetCell(2, 0).Text = "West";
        table.GetCell(2, 1).AddText("At risk").Bold();

        using PowerPointDocument scoped = PowerPointDocument.Create(ScopeTempPath(), p => p
            .Slide(s => s.Table(t => t
                .Header("Region", "Status")
                .Row("North", "On track")
                .Row(r => r.Cell("West").Cell(c => c.Text("At risk", run => run.Bold()))))));

        AssertSamePresentation(plain, scoped);
    }

    [Fact]
    public void Scope_CreateWithCompose_LeavesSavingToTheCaller() {
        string filePath = ScopeTempPath();
        using (PowerPointDocument deck = PowerPointDocument.Create(filePath, p => p.Slide(s => s.Title("Draft")))) {
            Assert.False(File.Exists(filePath));
            deck.Save();
        }

        try {
            using PowerPointDocument loaded = PowerPointDocument.Load(filePath);
            Assert.Single(loaded.Slides);
        } finally {
            File.Delete(filePath);
        }
    }

    private static string ScopeTempPath() => Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");

    private static readonly Regex ScopeRandomRelationshipId = new("\"R[0-9a-f]{16}\"");

    private static void AssertSamePresentation(PowerPointDocument expected, PowerPointDocument actual) {
        Dictionary<string, string> left = ReadPresentationParts(expected.ToBytes());
        Dictionary<string, string> right = ReadPresentationParts(actual.ToBytes());
        Assert.Equal(left.Keys.OrderBy(k => k, StringComparer.Ordinal), right.Keys.OrderBy(k => k, StringComparer.Ordinal));
        foreach (KeyValuePair<string, string> part in left) {
            Assert.True(part.Value == right[part.Key], $"Part {part.Key} differs.\nPlain: {part.Value}\nScoped: {right[part.Key]}");
        }
    }

    // XML parts of the presentation, without docProps (timestamps), with random relationship ids masked and
    // relationships compared by target, since their order carries no meaning.
    private static Dictionary<string, string> ReadPresentationParts(byte[] package) {
        var parts = new Dictionary<string, string>(StringComparer.Ordinal);
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        foreach (ZipArchiveEntry entry in archive.Entries) {
            if (!entry.FullName.EndsWith(".xml", StringComparison.Ordinal) && !entry.FullName.EndsWith(".rels", StringComparison.Ordinal)) continue;
            if (entry.FullName.StartsWith("docProps/", StringComparison.Ordinal)) continue;
            using Stream stream = entry.Open();
            XDocument xml = XDocument.Load(stream);
            if (xml.Root is { } relationships && relationships.Name.LocalName == "Relationships") {
                relationships.ReplaceNodes(relationships.Elements().OrderBy(e => (string?)e.Attribute("Target"), StringComparer.Ordinal).ToList());
            }
            parts[entry.FullName] = ScopeRandomRelationshipId.Replace(xml.ToString(SaveOptions.DisableFormatting), "\"R\"");
        }
        return parts;
    }
}
