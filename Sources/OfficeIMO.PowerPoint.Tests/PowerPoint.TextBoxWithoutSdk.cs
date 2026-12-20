using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>
/// Text box edits made without the SDK keep run formatting valid, write auto-fit in schema order, and survive a
/// read-only snapshot.
/// </summary>
public class PowerPointTextBoxWithoutSdkTests {
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    [Fact]
    public void ReplacingTextKeepsAPrefixTheRunFormattingInherited() {
        byte[] source = Rewrite(CreateDeck(), slide => slide.Replace("<a:r>",
            "<a:r xmlns:x=\"urn:officeimo:test\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">")
            .Replace("<a:t>Text", "<a:rPr lang=\"en-US\" mc:Ignorable=\"x\" x:flag=\"1\"/><a:t>Text"));
        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            presentation.Slides[0].TextBoxes.Single().Text = "Replaced";
            saved = presentation.ToBytes();
        }

        XElement slide = XElement.Parse(SlideXml(saved));
        XElement properties = slide.Descendants(A + "rPr").Single(element => element.Attribute(Mc + "Ignorable") != null);
        Assert.Equal("urn:officeimo:test", properties.GetNamespaceOfPrefix("x")?.NamespaceName);
    }

    [Fact]
    public void AutoFitGoesBeforeTheBodyExtensions() {
        byte[] source = Rewrite(CreateDeck(), slide => slide.Replace("<a:bodyPr/>",
            "<a:bodyPr><a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d></a:bodyPr>"));
        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            PowerPointTextBox box = presentation.Slides[0].TextBoxes.Single();
            box.TextAutoFit = PowerPointTextAutoFit.Shape;
            saved = presentation.ToBytes();
        }

        XElement body = XElement.Parse(SlideXml(saved)).Descendants(A + "bodyPr").Single();
        Assert.Equal(new[] { "spAutoFit", "scene3d" }, body.Elements().Select(element => element.Name.LocalName));
    }

    [Fact]
    public void AReadOnlySnapshotKeepsEditsMadeWithoutTheSdk() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()), new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        presentation.Slides[0].TextBoxes.Single().Name = "Renamed";

        using var snapshot = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
        Assert.Equal("Renamed", snapshot.Slides[0].TextBoxes.Single().Name);
    }

    [Fact]
    public void TheRunCallbackOfAddParagraphFormatsARunInTheParagraph() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()));
        PowerPointTextBox box = presentation.Slides[0].TextBoxes.Single();

        PowerPointParagraph paragraph = box.AddParagraph("First", configure: added => added.Text = "Second", run: run => run.Bold = true);
        Assert.Equal("SecondFirst", paragraph.Text);
        Assert.Contains(paragraph.Runs, run => run.Text == "First" && run.Bold);
    }

    [Fact]
    public void TextDirectionCanBeAuthoredChangedAndClearedOnTheSlide() {
        var modes = (OfficeDrawingTextDirection[])Enum.GetValues(typeof(OfficeDrawingTextDirection));
        using var deck = PowerPointDocument.Create();
        foreach (var mode in modes) deck.AddSlide().AddTextBox("Vertical").TextDirection = mode;
        using var loaded = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        for (int i = 0; i < modes.Length; i++) {
            var box = loaded.Slides[i].TextBoxes.Single();
            Assert.Equal(modes[i], box.TextDirection);
            box.TextDirection = i == 0 ? null : modes[i - 1];
        }
        byte[] edited = loaded.ToBytes();
        Assert.Null(XDocument.Parse(SlideXml(edited)).Descendants(A + "bodyPr").Single().Attribute("vert"));
        using var reopened = PowerPointDocument.Load(new MemoryStream(edited));
        Assert.Null(reopened.Slides[0].TextBoxes.Single().TextDirection);
        Assert.Equal(modes.Take(modes.Length - 1), reopened.Slides.Skip(1).Select(slide => slide.TextBoxes.Single().TextDirection!.Value));
    }

    private static byte[] CreateDeck() {
        using var presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddTextBox("Text");
        return presentation.ToBytes();
    }

    private static string SlideXml(byte[] package) => PackageEntries.ReadText(package, "ppt/slides/slide1.xml");

    private static byte[] Rewrite(byte[] package, Func<string, string> change) =>
        PackageEntries.Rewrite(package, "ppt/slides/slide1.xml", text => {
            string changed = change(text);
            Assert.NotEqual(text, changed);
            return changed;
        });
}
