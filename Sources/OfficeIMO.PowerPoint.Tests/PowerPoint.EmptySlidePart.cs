using System.IO.Compression;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointEmptySlidePartTests {
    [Fact]
    public void EmptySlidePartIsRejectedAsInvalidData() {
        var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide().AddTitle("Agenda");
            presentation.Save();
        }
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            package.GetEntry("ppt/slides/slide1.xml")!.Delete();
            package.CreateEntry("ppt/slides/slide1.xml");
        }
        stream.Position = 0;

        Assert.Throws<InvalidDataException>(() => {
            using PowerPointDocument document = PowerPointDocument.Load(stream);
            _ = document.Slides[0].Shapes.Count;
        });
    }
}
