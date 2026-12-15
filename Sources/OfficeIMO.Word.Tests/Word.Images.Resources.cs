using System.Reflection;
using OfficeIMO.Word;
using Xunit;
using Path = System.IO.Path;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_AddImageFromEmbeddedResource() {
            var filePath = Path.Combine(_directoryWithFiles, "DocumentFromResource.docx");
            using var document = WordDocument.Create(filePath);

            var paragraph = document.AddParagraph();
            using var resource = Assembly.GetExecutingAssembly().GetManifestResourceStream("OfficeIMO.Tests.Images.Kulek.jpg")!;
            paragraph.AddImage(resource, OfficeLength.Pixels(50), OfficeLength.Pixels(50), new OfficeIMO.Word.WordImageOptions { FileName = "Kulek.jpg" });

            Assert.Single(document.Images);
            document.Save();
        }
    }
}
