using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData("", 612D, 792D)]
        // Fractional twips are read as the nearest twip, as Word reads them: this is A4, not a missing size.
        [InlineData("<w:pgSz w:w=\"11905.511811023622\" w:h=\"16837.79527559055\"/>", 595.3D, 841.9D)]
        public void SaveAsPdf_SectionWithoutPageSizeUsesWordsLetterDefault(string pageSize, double width, double height) {
            using var package = new MemoryStream();
            using (WordDocument document = WordDocument.Create(package)) {
                document.AddParagraph("Body");
                document.Save();
            }
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
                string xml;
                using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                entry.Delete();
                using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
                writer.Write(Regex.Replace(xml, "<w:pgSz\\b[^>]*/>", pageSize));
            }
            package.Position = 0;

            using WordDocument loaded = WordDocument.Load(package);
            using var pdf = new MemoryStream();
            loaded.SaveAsPdf(pdf);

            using PdfPigDocument output = PdfPigDocument.Open(pdf.ToArray());
            Assert.Equal(width, output.GetPage(1).Width, 0);
            Assert.Equal(height, output.GetPage(1).Height, 0);
        }
    }
}
