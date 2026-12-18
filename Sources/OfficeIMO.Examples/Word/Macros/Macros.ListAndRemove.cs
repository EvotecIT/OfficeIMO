using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Macros {
        public static void Example_ListAndRemoveMacro(string templatesPath, string folderPath, bool openWord) {
            Console.WriteLine("[*] Listing and removing macro modules");
            string macroDocPath = Path.Combine(folderPath, "DocumentWithMacro.docm");

            using (WordDocument document = WordDocument.Load(macroDocPath)) {
                if (document.InspectVbaProject() is { } project) {
                    foreach (string macro in project.ModuleNames) {
                        Console.WriteLine($"Found macro: {macro}");
                        try {
                            document.RemoveVbaModule(macro);
                        } catch (NotSupportedException) {
                            Console.WriteLine($"Kept host document module: {macro}");
                        }
                    }
                }
                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
