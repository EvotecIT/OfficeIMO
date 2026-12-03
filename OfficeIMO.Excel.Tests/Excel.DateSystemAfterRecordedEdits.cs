using System.IO.Compression;
using System.Text;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void DateSystemChangeAfterACellEditKeepsDatesWithAUtf16Stylesheet() {
            var first = new DateTime(2024, 1, 15);
            var second = new DateTime(2025, 6, 30);
            using var package = new MemoryStream();
            using (ExcelDocument created = ExcelDocument.Create(package)) {
                created.AddSheet("Dates").CellValue(1, 1, first);
                created.Save();
            }
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry styles = archive.GetEntry("xl/styles.xml")!;
                string xml;
                using (var reader = new StreamReader(styles.Open(), Encoding.UTF8)) xml = reader.ReadToEnd();
                styles.Delete();
                xml = xml.Replace("encoding=\"UTF-8\"", "encoding=\"UTF-16\"").Replace("encoding=\"utf-8\"", "encoding=\"UTF-16\"");
                if (!xml.StartsWith("<?xml", StringComparison.Ordinal)) xml = "<?xml version=\"1.0\" encoding=\"UTF-16\"?>" + xml;
                using var writer = new StreamWriter(archive.CreateEntry("xl/styles.xml").Open(), new UnicodeEncoding(false, true));
                writer.Write(xml);
            }

            using var saved = new MemoryStream();
            package.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(package)) {
                document["Dates"].CellValue(2, 1, second);
                document.DateSystem = ExcelDateSystem.NineteenFour;
                document.Save(saved);
            }

            saved.Position = 0;
            using ExcelDocument reopened = ExcelDocument.Load(saved);
            Assert.Equal(ExcelDateSystem.NineteenFour, reopened.DateSystem);
            Assert.Equal(first, ExcelDateSystemConverter.FromSerial(reopened["Dates"].Cell(1, 1).GetValue<double>(), ExcelDateSystem.NineteenFour));
            Assert.Equal(second, ExcelDateSystemConverter.FromSerial(reopened["Dates"].Cell(2, 1).GetValue<double>(), ExcelDateSystem.NineteenFour));
        }
    }
}
