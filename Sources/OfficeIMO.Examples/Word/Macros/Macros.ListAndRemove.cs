using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Macros {
        public static void Example_ListAndRemoveMacro(string templatesPath, string folderPath, bool openWord) {
            Console.WriteLine("[*] Listing and removing macro modules");
            string macroDocPath = Path.Combine(folderPath, "DocumentWithMacro.docm");

            using (WordDocument document = WordDocument.Load(macroDocPath)) {
                foreach (string macro in document.InspectVbaProject()?.ModuleNames ?? Array.Empty<string>()) {
                    Console.WriteLine($"Found macro: {macro}");
                }
                document.RemoveVbaProject();
                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
