using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfGeneratedNavigationRegressionTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ListItemBookmarksTargetTheItemIncludingItsBody(bool columns) {
        var items = new[] { new PdfListItem("First item", bookmarkName: "item") {
            BookmarkAliases = new[] { "item-alias" }
        } };
        var document = PdfDocument.Create(TaggedOptions());
        if (columns) document.Compose(c => c.Page(p => p.Content(content => content.Row(row =>
            row.PercentColumn(100, column => column.NumberedList(items))))));
        else document.RichNumbered(items);
        document.Paragraph(p => {
            p.AddBookmarkLink("Read item", "item");
            p.AddText(" ");
            p.AddBookmarkLink("Read the same item", "item-alias");
        });

        byte[] bytes = document.ToBytes();
        var raw = PdfReadDocument.Open(bytes).RawStructure();
        var links = raw.Objects.Where(obj => obj.Value.Entries.TryGetValue("Subtype", out var type) && type.Text == "Link").ToArray();
        Assert.Equal(2, links.Length);
        int[] targets = links.Select(link => link.Value.Entries["A"].Entries["SD"].Items[0].ReferenceObjectNumber!.Value).ToArray();
        Assert.Equal(targets[0], targets[1]);
        Assert.Equal("LI", raw.GetObject(targets[0])!.Value.Entries["S"].Text);
        var destinations = PdfInspector.Inspect(bytes).NamedDestinations;
        Assert.Equal(2, destinations.Count);
        Assert.Equal(destinations[0].PageNumber, destinations[1].PageNumber);
        Assert.Equal(destinations[0].DestinationTop, destinations[1].DestinationTop);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ForwardOnlyNamedLinksCompleteWithOrWithoutAStructureTarget(bool taggedTarget, bool strict) {
        var options = strict ? StrictOptions() : TaggedOptions();
        options.ObjectSerializationMode = PdfObjectSerializationMode.ForwardOnly;
        byte[] bytes = PdfDocument.Create(options).WithInfo(title: "Forward-only navigation").Canvas(canvas => {
            if (taggedTarget) canvas.Structure(PdfCanvasStructureRole.Section, section => section
                .NamedDestination("target", global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20)).Text("Target", global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(20)));
            else canvas.NamedDestination("target", global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20)).Text("Target", global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(20));
            canvas.LinkToNamedDestination("target", global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(20), "Read target");
        }).ToBytes();

        var read = PdfReadDocument.Open(bytes);
        Assert.Single(read.NamedDestinations);
        var link = Assert.Single(read.RawStructure().Objects, obj => obj.Value.Entries.TryGetValue("Subtype", out var type) && type.Text == "Link");
        Assert.Equal("GoTo", link.Value.Entries["A"].Entries["S"].Text);
        Assert.Equal(taggedTarget, link.Value.Entries["A"].Entries.ContainsKey("SD"));
    }

    [Theory]
    [InlineData("image")]
    [InlineData("text")]
    [InlineData("radio")]
    public void FullyClippedDeferredObjectsDoNotClaimTheNextVisibleBookmarkTarget(string kind) {
        byte[] image = PdfPngTestImages.CreateRgbPng(2, 2);
        var style = new PdfFormFieldStyle { AlternateName = "Hidden control" };
        var document = PdfDocument.Create(StrictOptions()).WithInfo(title: "Clipped target").Bookmark("target").Canvas(canvas => canvas
            .Clip(global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), clipped => {
                if (kind == "image") clipped.Image(image, global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), alternativeText: "Hidden image");
                else if (kind == "radio") clipped.RadioButton("hidden", "Yes", true, global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), style: style);
                else clipped.TextField("hidden", "", global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), style: style);
            }))
            .Paragraph(p => { p.AddText("Visible target "); p.AddBookmarkLink("Return", "target"); });

        var raw = PdfReadDocument.Open(document.ToBytes()).RawStructure();
        var link = Assert.Single(raw.Objects, obj => obj.Value.Entries.TryGetValue("Subtype", out var type) && type.Text == "Link");
        int target = link.Value.Entries["A"].Entries["SD"].Items[0].ReferenceObjectNumber!.Value;
        Assert.Equal("P", raw.GetObject(target)!.Value.Entries["S"].Text);
    }

    [Theory]
    [InlineData("image", "text", "P")]
    [InlineData("field", "text", "P")]
    [InlineData("radio", "text", "P")]
    [InlineData("image", "image", "Figure")]
    [InlineData("field", "field", "Form")]
    [InlineData("mixed", "text", "P")]
    public void ClippedTargetsFallForwardToTheirFirstSurvivingSiblingInsideTheClip(string hidden, string visible, string expectedRole) {
        byte[] image = PdfPngTestImages.CreateRgbPng(2, 2);
        var style = new PdfFormFieldStyle { AlternateName = "Named control" };
        byte[] bytes = PdfDocument.Create(StrictOptions()).WithInfo(title: "Clipped sibling target").Bookmark("target")
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(80), global::OfficeIMO.OfficeLength.Points(80), clipped => {
                if (hidden == "image" || hidden == "mixed") clipped.Image(image, global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), alternativeText: "Clipped figure");
                if (hidden == "field" || hidden == "mixed") clipped.TextField("hidden", "", global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(150), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), style: style);
                if (hidden == "radio") clipped.RadioButton("hidden", "Yes", true, global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), style: style);
                if (visible == "text") clipped.Text("Visible sibling", global::OfficeIMO.OfficeLength.Points(25), global::OfficeIMO.OfficeLength.Points(25), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(20));
                else if (visible == "image") clipped.Image(image, global::OfficeIMO.OfficeLength.Points(25), global::OfficeIMO.OfficeLength.Points(25), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), alternativeText: "Visible sibling");
                else clipped.CheckBox("visible", false, global::OfficeIMO.OfficeLength.Points(25), global::OfficeIMO.OfficeLength.Points(25), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), style: style);
            }))
            .Paragraph(p => { p.AddText("Later outside paragraph "); p.AddBookmarkLink("Return", "target"); }).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        var raw = PdfReadDocument.Open(bytes).RawStructure();
        var link = Assert.Single(raw.Objects, obj => obj.Value.Entries.TryGetValue("Subtype", out var type) && type.Text == "Link");
        int target = link.Value.Entries["A"].Entries["SD"].Items[0].ReferenceObjectNumber!.Value;
        var firstSurvivingSibling = raw.Objects.First(obj => obj.Value.Entries.TryGetValue("Type", out var type) && type.Text == "StructElem"
            && obj.Value.Entries["S"].Text == expectedRole);
        Assert.Equal(firstSurvivingSibling.ObjectNumber, target);
    }

    private static PdfCreateOptions StrictOptions() {
        string? font = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(font);
        return new PdfCreateOptions().FontFamily("Carlito", font!).PdfUa(PdfComplianceProfile.PdfUa2, "en");
    }

    private static PdfCreateOptions TaggedOptions() => new PdfCreateOptions().ConfigurePdfUaGroundwork(PdfComplianceProfile.PdfUa2, "en");
}
