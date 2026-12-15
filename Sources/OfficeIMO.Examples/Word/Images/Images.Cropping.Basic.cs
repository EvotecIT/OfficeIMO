using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Images {
        internal static void Example_ImageCroppingBasic(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with cropped image");
            var filePath = System.IO.Path.Combine(folderPath, "ImageCroppingBasic.docx");
            var imagePaths = System.IO.Path.Combine(System.IO.Directory.GetCurrentDirectory(), "Images");

            using var document = WordDocument.Create(filePath);
            var paragraph = document.AddParagraph("Cropped picture below:");
            paragraph.AddImage(System.IO.Path.Combine(imagePaths, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(200), OfficeIMO.OfficeLength.Pixels(200));
            var image = Guard.NotNull(paragraph.Image, "Paragraph should contain an image for cropping.");

            image.Crop = new OfficeImageSourceCrop(left: 0.1, top: 0.1, right: 0.1, bottom: 0.1);

            document.Save();
            if (openWord) document.OpenInApplication();
        }
    }
}
