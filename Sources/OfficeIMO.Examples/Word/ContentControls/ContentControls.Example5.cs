using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class ContentControls {
        internal static void Example_FormattedContentControls(string folderPath, bool openWord) {
            Console.WriteLine("[*] Content controls with formatting");
            string filePath = Path.Combine(folderPath, "DocumentContentControlsFormatting.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var para1 = document.AddParagraph("Formatted (properties): ");
                var sdt1 = para1.AddStructuredDocumentTag(text: "Property styled", alias: "AliasProps", tag: "TagProps");
                sdt1.Bold = true;
                sdt1.Italic = true;
                sdt1.UnderlineStyle = OfficeTextDecorationStyle.Single;
                sdt1.FontFamily = "Calibri";
                sdt1.FontSize = global::OfficeIMO.OfficeLength.Points(12);
                sdt1.Color = OfficeColor.Parse("2F5597");
                sdt1.Highlight = WordHighlightColor.Yellow;

                var para2 = document.AddParagraph("Formatted (fluent): ");
                para2.AddStructuredDocumentTag(text: "Fluent styled", alias: "AliasFluent", tag: "TagFluent")
                    .Bold()
                    .Italic()
                    .UnderlineStyle(OfficeTextDecorationStyle.Single)
                    .FontFamily("Calibri")
                    .FontSize(global::OfficeIMO.OfficeLength.Points(14))
                    .Color(OfficeColor.Parse("C00000"))
                    .Highlight(WordHighlightColor.LightGray);

                document.Save();
                if (openWord) document.OpenInApplication();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var props = Guard.NotNull(document.GetContentControl<WordStructuredDocumentTag>("TagProps", WordContentControlFormKey.Tag), "Structured document tag 'TagProps' was not found.");
                Console.WriteLine($"Props control: {props.Text} bold={props.Bold} font={props.FontFamily} size={props.FontSize}");

                var fluent = Guard.NotNull(document.GetContentControl<WordStructuredDocumentTag>("TagFluent", WordContentControlFormKey.Tag), "Structured document tag 'TagFluent' was not found.");
                fluent.UnderlineStyle(OfficeTextDecorationStyle.Double)
                    .Color(OfficeColor.Parse("0070C0"));

                document.Save();
                if (openWord) document.OpenInApplication();
            }
        }
    }
}
