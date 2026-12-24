using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using System.IO.Compression;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word records the room a shadow or glow needs beside a drawing, and aligns the drawing together with that room.
    [Theory]
    [InlineData("left", 9D)]
    [InlineData("right", -5D)]
    [InlineData("center", 2D)]
    public void SaveAsPdf_AlignedPictureKeepsItsEffectExtentInsideTheMargin(string alignment, double moved) {
        double Left(string extent) {
            using var stream = new MemoryStream();
            using (WordDocument document = WordDocument.Create()) {
                using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
                WordImage image = document.AddParagraph("ANCHOR").AddImage(source, OfficeLength.Points(100D), OfficeLength.Points(50D),
                    new WordImageOptions { FileName = "aligned.png", Wrapping = WordTextWrapping.InFrontOfText });
                image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Margin;
                image.HorizontalPositionOffset = OfficeLength.Points(0D);
                document.Save(stream);
            }
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry part = archive.GetEntry("word/document.xml")!;
                string xml;
                using (var reader = new StreamReader(part.Open())) xml = reader.ReadToEnd();
                xml = System.Text.RegularExpressions.Regex.Replace(xml, "<wp:effectExtent[^>]*>", extent);
                xml = System.Text.RegularExpressions.Regex.Replace(xml, "(<wp:positionH .*?>)<wp:posOffset>0</wp:posOffset>", "$1<wp:align>" + alignment + "</wp:align>");
                part.Delete();
                using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
                writer.Write(xml);
            }
            stream.Position = 0;
            using WordDocument loaded = WordDocument.Load(stream);
            using PdfPigDocument pdf = PdfPigDocument.Open(loaded.ToPdf().ToBytes());
            return Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Left;
        }

        Assert.Equal(moved, Left("<wp:effectExtent l=\"114300\" t=\"0\" r=\"63500\" b=\"0\"/>") - Left("<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>"), 1);
    }
}
