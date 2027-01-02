using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointCreationIdTests {
    [Fact]
    public void NewShapes_GetACreationIdOnSlidesThatUseThem() {
        byte[] source = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Assets", "PowerPointTemplates", "PowerPointWithTitle.pptx"));
        string[] before = Ids(source);
        Assert.NotEmpty(before);

        string[] after = Ids(AddBoxes(source));
        Assert.Equal(before, after.Where(before.Contains));
        Assert.Equal(before.Length + 2, after.Length);
        Assert.Equal(after.Length, after.Distinct().Count());
        Assert.All(after, id => Assert.True(Guid.TryParseExact(id, "B", out _), id));
        Assert.Equal(after, Ids(AddBoxes(source)));
    }

    private static byte[] AddBoxes(byte[] source) {
        using var presentation = PowerPointDocument.Load(new MemoryStream(source));
        presentation.Slides[0].AddTextBox("Same");
        presentation.Slides[0].AddTextBox("Same");
        using var output = new MemoryStream();
        presentation.Save(output);
        return output.ToArray();
    }

    private static string[] Ids(byte[] package) {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(package));
        using Stream part = archive.GetEntry("ppt/slides/slide1.xml")!.Open();
        return XDocument.Load(part).Descendants().Where(element => element.Name.LocalName == "creationId" && element.Name.NamespaceName.EndsWith("drawing/2014/main", StringComparison.Ordinal))
            .Select(element => (string)element.Attribute("id")!).ToArray();
    }
}
