using System.Xml.Linq;
using OfficeIMO.ContentSafety;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointCompatibilityReportTests {
    private static readonly XNamespace Presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    [Fact]
    public void ContentSafetyReportsBothCompatibilityBranchesAndCleansOnlyTheSelectedRun() {
        using var authored = PowerPointDocument.Create();
        PowerPointSlide slide = authored.AddSlide();
        slide.AddTextBox("Ordinary slide text");
        byte[] fixture = RewriteSlide(authored, slide, root => {
            XElement paragraph = root.Descendants(Drawing + "p").Single();
            XElement tiny = new(Drawing + "r", new XElement(Drawing + "rPr", new XAttribute("sz", "100")),
                new XElement(Drawing + "t", "Small-text example"));
            XElement transparent = new(Drawing + "r",
                new XElement(Drawing + "rPr", new XElement(Drawing + "solidFill",
                    new XElement(Drawing + "srgbClr", new XAttribute("val", "000000"),
                        new XElement(Drawing + "alpha", new XAttribute("val", "0"))))),
                new XElement(Drawing + "t", "Transparent example"));
            paragraph.Element(Drawing + "r")!.AddAfterSelf(Alternate(tiny, transparent));
            root.Add(new XElement(Presentation + "extLst", new XElement(Presentation + "ext",
                new XAttribute("uri", "urn:sample:metadata"), new XElement(tiny))));
        });

        OfficeContentSafetyReport report = PowerPointDocument.InspectContentSafety(fixture);
        OfficeContentSafetyFinding small = Assert.Single(report.Findings, item => item.Kind == OfficeContentConcealmentKind.TinyText);
        Assert.Equal("Small-text example", small.TextPreview);
        OfficeContentSafetyFinding clear = Assert.Single(report.Findings, item => item.Kind == OfficeContentConcealmentKind.TransparentText);
        Assert.Equal("Transparent example", clear.TextPreview);

        OfficeContentCleanupResult cleaned = PowerPointDocument.RemoveSelectedContent(fixture,
            new OfficeContentCleanupSelection(new[] { small.Id }));
        Assert.DoesNotContain(cleaned.After.Findings, item => item.Kind == OfficeContentConcealmentKind.TinyText);
        Assert.Contains(cleaned.After.Findings, item => item.Kind == clear.Kind && item.TextPreview == clear.TextPreview);
        using var reopened = PowerPointDocument.Load(new MemoryStream(cleaned.Output));
        XElement saved = XElement.Parse(Encoding.UTF8.GetString(reopened.Slides[0].PartRef.ReadBytes()));
        XElement alternate = Assert.Single(saved.Descendants(Compatibility + "AlternateContent"));
        Assert.Empty(alternate.Element(Compatibility + "Choice")!.Descendants(Drawing + "t").Single().Value);
        Assert.Equal("Transparent example", alternate.Element(Compatibility + "Fallback")!.Descendants(Drawing + "t").Single().Value);
        Assert.Equal("Ordinary slide text", alternate.ElementsBeforeSelf(Drawing + "r").Single().Element(Drawing + "t")!.Value);
    }

    [Fact]
    public void FeatureReportCountsContentAndReferencesInsidePreservedBranches() {
        using var authored = PowerPointDocument.Create();
        PowerPointSlide slide = authored.AddSlide();
        slide.AddTextBox("Choice text").SetHyperlink(new Uri("https://example.test/compatibility"));
        slide.AddTable(1, 1).GetCell(0, 0).Text = "Fallback table";
        slide.AddImage(Path.Combine(AppContext.BaseDirectory, "Images", "BackgroundImage.png"));
        byte[] fixture = RewriteSlide(authored, slide, root => {
            XElement tree = root.Descendants(Presentation + "spTree").Single();
            XElement shape = tree.Element(Presentation + "sp")!;
            XElement picture = tree.Element(Presentation + "pic")!;
            XElement table = tree.Element(Presentation + "graphicFrame")!;
            shape.ReplaceWith(Alternate(new object[] { shape, picture }, table));
            picture.Remove();
            table.Remove();
            root.Add(new XElement(Presentation + "timing", new XElement(Presentation + "tnLst",
                Alternate(new XElement(Presentation + "animMotion"), new XElement(Presentation + "animRot")))));
        });

        using var reopened = PowerPointDocument.Load(new MemoryStream(fixture));
        PowerPointFeatureReport report = reopened.InspectFeatures();
        foreach (string feature in new[] { "Text boxes", "Images", "Tables", "External relationships" }) {
            Assert.Equal(1, Assert.Single(report.FindFeatures(feature)).Count);
        }
        Assert.Equal(2, Assert.Single(report.FindFeatures("Typed timeline actions")).Count);
    }

    [Fact]
    public void FeatureReportRecognizesChartWorkbookReferencedInACompatibilityBranch() {
        XNamespace chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        using var authored = PowerPointDocument.Create();
        PowerPointSlide slide = authored.AddSlide();
        slide.AddChart();
        string partName = slide.PartRef.RelatedPart(OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "chart").Name;
        byte[] fixture = PowerPointUnchangedSaveTests.Rewrite(authored.ToBytes(), partName.TrimStart('/'), xml => {
            XElement root = XElement.Parse(xml);
            XElement reference = root.Elements(chart + "externalData").Single();
            reference.ReplaceWith(Alternate(null, reference));
            return root.ToString(SaveOptions.DisableFormatting);
        });

        using var reopened = PowerPointDocument.Load(new MemoryStream(fixture));
        PowerPointFeatureReport report = reopened.InspectFeatures();
        Assert.Contains("Microsoft_Excel_Worksheet", string.Join(" ", Assert.Single(report.FindFeatures("Charts")).Details));
        Assert.Empty(report.FindFeatures("Embedded packages"));
    }

    [Fact]
    public void CommentReportsReadCompatibilityTextFromBothBranches() {
        using var authored = PowerPointDocument.Create();
        PowerPointSlide slide = authored.AddSlide();
        authored.AddModernComment(slide, new PowerPointCommentAuthor("Reviewer", "R"), "Choice comment");
        string partName = slide.PartRef.RelatedPart(PowerPointDocument.ModernReviewCommentsRelationship).Name;
        byte[] source = authored.ToBytes();
        byte[] fixture = PowerPointUnchangedSaveTests.Rewrite(source, partName.TrimStart('/'), xml => {
            XElement root = XElement.Parse(xml);
            XElement run = root.Descendants(Drawing + "r").Single();
            XElement fallback = new(run);
            fallback.Element(Drawing + "t")!.Value = "Fallback comment";
            run.ReplaceWith(Alternate(run, fallback));
            return root.ToString(SaveOptions.DisableFormatting);
        });

        const string expected = "Choice commentFallback comment";
        using var reopened = PowerPointDocument.Load(new MemoryStream(fixture));
        Assert.Equal(expected, Assert.Single(reopened.InspectReviewComments().Comments).Text);
        OfficeContentSafetyReport report = reopened.InspectLoadedContentSafety(
            new OfficeContentSafetyOptions { IncludeNonPrimaryContent = true });
        Assert.Contains(report.Findings, item => item.Kind == OfficeContentConcealmentKind.NonPrimaryContent && item.TextPreview == expected);
    }

    private static XElement Alternate(object? choice, object fallback) => new(Compatibility + "AlternateContent",
        new XElement(Compatibility + "Choice", new XAttribute("Requires", "p14"),
            new XAttribute(XNamespace.Xmlns + "p14", "http://schemas.microsoft.com/office/powerpoint/2010/main"), choice),
        new XElement(Compatibility + "Fallback", fallback));

    private static byte[] RewriteSlide(PowerPointDocument authored, PowerPointSlide slide, Action<XElement> rewrite) =>
        PowerPointUnchangedSaveTests.Rewrite(authored.ToBytes(), slide.PartRef.Name.TrimStart('/'), xml => {
            XElement root = XElement.Parse(xml);
            rewrite(root);
            return root.ToString(SaveOptions.DisableFormatting);
        });
}
