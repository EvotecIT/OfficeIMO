using OfficeIMO.Word;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Examples.Html {
    internal static partial class Html {
        public static async Task Example_Html10_OptionsAndAsync(string folderPath, bool openWord) {
            Console.WriteLine("[*] HTML Options + Async: head tags, classes, async round-trip");

            using var doc = WordDocument.Create();
            doc.AddParagraph("Async and Options").Style = WordParagraphStyle.Heading1;
            var p = doc.AddParagraph("Styled text ");
            p.AddText("bold").Bold = true;

            // Save HTML synchronously with basic options
            string syncPath = Path.Combine(folderPath, "Html10_Options.sync.html");
            var options = new WordHtmlExportOptions {
                IncludeFontStyles = true,
                IncludeListStyles = true
            };
            options.AdditionalMetaTags.Add(new WordHtmlMetaTag("x-example", "demo"));
            // Example link tag
            options.AdditionalLinkTags.Add(new WordHtmlLinkTag("stylesheet", "/css/site.css"));
            options.DocumentOutput.DefaultStyles = OfficeHtmlStyleDelivery.Inline;
            doc.SaveAsHtml(syncPath, options);

            // Also generate HTML asynchronously
            string asyncPath = Path.Combine(folderPath, "Html10_Options.async.html");
            await doc.SaveAsHtmlAsync(asyncPath);

            // Round-trip both sync and async html strings
            string htmlSync = doc.ToHtml(new WordHtmlExportOptions { IncludeFontStyles = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.Inline } });
            using var roundTripSync = OfficeIMO.Html.HtmlConversionDocument.Parse(htmlSync).ToWord(new HtmlWordExportOptions { FontFamily = "Calibri" });

            string htmlForAsyncImport = doc.ToHtml();
            using var roundTripAsync = (await OfficeIMO.Html.HtmlConversionDocument.Parse(htmlForAsyncImport).ToWordAsync()).Value;

            Console.WriteLine($"✓ Created: {syncPath}");
            Console.WriteLine($"✓ Created: {asyncPath}");

            if (openWord) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(syncPath) { UseShellExecute = true });
            }
        }
    }
}
