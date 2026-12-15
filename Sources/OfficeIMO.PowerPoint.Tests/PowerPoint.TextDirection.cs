using System.IO.Compression;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointTextDirectionTests {
    [Fact]
    public void EveryTextDirectionWritesItsDrawingMlValueAndReadsBack() {
        var expected = new Dictionary<OfficeDrawingTextDirection, string> {
            [OfficeDrawingTextDirection.Horizontal] = "horz",
            [OfficeDrawingTextDirection.Vertical] = "vert",
            [OfficeDrawingTextDirection.Vertical270] = "vert270",
            [OfficeDrawingTextDirection.WordArtVertical] = "wordArtVert",
            [OfficeDrawingTextDirection.EastAsianVertical] = "eaVert",
            [OfficeDrawingTextDirection.MongolianVertical] = "mongolianVert",
            [OfficeDrawingTextDirection.WordArtVerticalRightToLeft] = "wordArtVertRtl",
        };
        Assert.Equal(Enum.GetValues(typeof(OfficeDrawingTextDirection)).Length, expected.Count);

        byte[] saved;
        using (var presentation = PowerPointDocument.Create()) {
            var slide = presentation.AddSlide();
            double top = 10D;
            foreach (var direction in expected.Keys) {
                var box = slide.AddTextBox(direction.ToString(), global::OfficeIMO.OfficeLength.Points(10),
                    global::OfficeIMO.OfficeLength.Points(top), global::OfficeIMO.OfficeLength.Points(200),
                    global::OfficeIMO.OfficeLength.Points(40));
                box.TextDirection = direction;
                top += 50D;
            }
            saved = presentation.ToBytes();
        }

        using (var archive = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read)) {
            using var reader = new StreamReader(archive.GetEntry("ppt/slides/slide1.xml")!.Open());
            string slideXml = reader.ReadToEnd();
            foreach (string token in expected.Values) {
                Assert.Contains($"vert=\"{token}\"", slideXml, StringComparison.Ordinal);
            }
        }

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        var boxes = reopened.Slides[0].TextBoxes;
        foreach (var pair in expected) {
            Assert.Equal(pair.Key, Assert.Single(boxes, box => box.Text == pair.Key.ToString()).TextDirection);
        }
    }
}
