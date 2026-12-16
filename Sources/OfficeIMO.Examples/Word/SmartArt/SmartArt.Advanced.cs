using OfficeIMO.Word;
using OfficeIMO.Drawing;

namespace OfficeIMO.Examples.Word {
    internal static partial class SmartArt {
        internal static void Example_AddAdvancedSmartArt(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with multiple SmartArt diagrams");
            string filePath = System.IO.Path.Combine(folderPath, "SmartArtAdvanced.docx");
            using WordDocument document = WordDocument.Create(filePath);
            document.AddSmartArt(OfficeDiagramKind.Hierarchy);
            document.AddParagraph("Between diagrams");
            document.AddSmartArt(OfficeDiagramKind.Cycle);
            document.AddSmartArt(OfficeDiagramKind.PictureOrgChart);
            document.Save();
            if (openWord) document.OpenInApplication();
        }
    }
}
