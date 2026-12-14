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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Scope_SubtitleAndBullets_StackBelowTheTitleInAnyOrder(bool titleLast) {
        using PowerPointDocument deck = PowerPointDocument.Create(ScopeTempPath(), p => p.Slide(s => {
            if (!titleLast) s.Title("Weekly service status");
            s.Bullets("North leads", "West is recovering").Subtitle("Three regions");
            if (titleLast) s.Title("Weekly service status");
        }));

        PowerPointSlide slide = deck.Slides[0];
        PowerPointTextBox title = slide.TextBoxes.Single(box => box.Text == "Weekly service status");
        PowerPointTextBox subtitle = slide.TextBoxes.Single(box => box.Text == "Three regions");
        PowerPointTextBox bullets = slide.TextBoxes.Single(box => box.Paragraphs.Count == 2);
        Assert.Equal(new[] { "North leads", "West is recovering" }, bullets.Paragraphs.Select(paragraph => paragraph.Text));
        Assert.All(bullets.Paragraphs, paragraph => Assert.Equal("\u2022", paragraph.BulletCharacter));
        Assert.True(subtitle.Top >= title.Top + title.Height);
        Assert.True(bullets.Top >= subtitle.Top + subtitle.Height);
        Assert.Throws<InvalidOperationException>(() => slide.AddSubtitle("Second"));
    }

    [Theory]
    [InlineData(false, 120D)]
    [InlineData(true, 120D)]
    [InlineData(true, 400D)]
    public void AddSubtitle_InATemplatePlaceholder_KeepsItsFrameAndTheBulletsClear(bool bulletsFirst, double top) {
        using PowerPointDocument created = PowerPointDocument.Create();
        int layout = created.GetLayoutIndex(PowerPointSlideLayoutType.Text);
        created.SetLayoutPlaceholderBounds(0, layout, PowerPointPlaceholderType.SubTitle,
            new PowerPointLayoutBox(OfficeLength.Points(60), OfficeLength.Points(top), OfficeLength.Points(600), OfficeLength.Points(90)), createIfMissing: true);
        created.AddSlide(0, layout);
        using PowerPointDocument template = PowerPointDocument.Load(new MemoryStream(created.ToBytes()));
        PowerPointSlide slide = template.AddSlide(0, layout);

        slide.AddTitle("Weekly service status");
        if (bulletsFirst) slide.AddBullets(new[] { "North leads", "West is recovering" });
        PowerPointTextBox subtitle = slide.AddSubtitle("Three regions");
        if (!bulletsFirst) slide.AddBullets(new[] { "North leads", "West is recovering" });

        PowerPointTextBox bullets = slide.TextBoxes.Single(box => box.Paragraphs.Count == 2);
        Assert.Equal(top, subtitle.Top.ToPoints(), 1);
        Assert.Equal(90D, subtitle.Height.ToPoints(), 1);
        Assert.True(bullets.Height > OfficeLength.Zero);
        Assert.True(bullets.Top >= subtitle.Top + subtitle.Height || bullets.Top + bullets.Height <= subtitle.Top,
            $"Bullets {bullets.Top.ToPoints()}+{bullets.Height.ToPoints()} overlap the subtitle.");
    }

    [Fact]
    public void AddSubtitle_AfterALongTitleWasSplit_KeepsBothTexts() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide();
        string tail = "the migration finished early in every region, the remaining work is documentation, and the support team takes over the service on the first of March";
        slide.AddTitle("Weekly service status for the European regions: " + tail);
        slide.AddSubtitle("Three regions");

        Assert.Equal(2, slide.TextBoxes.Count());
        string text = slide.TextBoxes.Single(box => box.Text.Contains("Three regions")).Text;
        Assert.Contains("migration finished early", text);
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

    [Fact]
    public void Scope_ShapeFillStrokeAndChartWithNullOptions_MatchPlainCalls() {
        var data = new OfficeChartData(new[] { "North", "West" }, new[] { new OfficeSeries("Revenue", new[] { 12d, 9d }) });
        OfficeColor teal = OfficeColor.Parse("#0F766E");

        using PowerPointDocument plain = PowerPointDocument.Create(ScopeTempPath());
        PowerPointSlide slide = plain.AddSlide();
        slide.AddRectangle(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(4), OfficeLength.Centimeters(2))
            .Fill(teal).Stroke(OfficeColor.Black, OfficeLength.Points(2));
        slide.AddChart(OfficeChartType.ColumnClustered, data, null);

        using PowerPointDocument scoped = PowerPointDocument.Create(ScopeTempPath(), p => p.Slide(s => s
            .Rectangle(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(4), OfficeLength.Centimeters(2),
                configure: shape => shape.Fill(teal).Stroke(OfficeColor.Black, OfficeLength.Points(2)))
            .Chart(OfficeChartType.ColumnClustered, data, null)));

        AssertSamePresentation(plain, scoped);
    }

    [Fact]
    public void Scope_TableBuilder_RejectsCellsAddedFromACellCallback() {
        InvalidOperationException error = Assert.Throws<InvalidOperationException>(() => PowerPointDocument.Create(ScopeTempPath(), p => p
            .Slide(s => s.Table(t => t.Row(r => r.Cell("A", _ => r.Cell("B")))))));

        Assert.Contains("final size", error.Message);
    }

    [Fact]
    public void Scope_ComposeFailure_ReleasesThePresentationWithoutSavingIt() {
        string filePath = ScopeTempPath();
        PowerPointDocument? captured = null;

        Assert.Throws<FormatException>(() => PowerPointDocument.Create(filePath, p => {
            captured = p.Model;
            p.Slide(s => s.Title("Partial"));
            throw new FormatException("compose failed");
        }, new PowerPointCreateOptions { PersistenceMode = DocumentPersistenceMode.SaveOnDispose }));

        Assert.Throws<ObjectDisposedException>(() => captured!.Save());
        Assert.False(File.Exists(filePath));
    }

    private static string ScopeTempPath() => Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");

    private static void AssertSamePresentation(PowerPointDocument expected, PowerPointDocument actual) =>
        OpenXmlComparableParts.AssertSame(expected.ToBytes(), actual.ToBytes(), RemoveChartAxisIds);

    // Chart axis ids are random per write; the axes still pair up through their order.
    private static void RemoveChartAxisIds(System.Xml.Linq.XDocument xml) {
        foreach (System.Xml.Linq.XElement element in xml.Descendants().Where(e => e.Name.LocalName is "axId" or "crossAx")) {
            element.SetAttributeValue("val", "axis");
        }
    }
}
