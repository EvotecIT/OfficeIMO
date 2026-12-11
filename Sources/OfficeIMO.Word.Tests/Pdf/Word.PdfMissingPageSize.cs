using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void SaveAsPdf_SectionWithoutPageSizeUsesWordsLetterDefault() {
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
                writer.Write(Regex.Replace(xml, "<w:pgSz\\b[^>]*/>", string.Empty));
            }
            package.Position = 0;

            using WordDocument loaded = WordDocument.Load(package);
            using var pdf = new MemoryStream();
            loaded.SaveAsPdf(pdf);

            using PdfPigDocument output = PdfPigDocument.Open(pdf.ToArray());
            Assert.Equal(612D, output.GetPage(1).Width, 1);
            Assert.Equal(792D, output.GetPage(1).Height, 1);
        }
    }
}
