using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    internal static class ExcelWorksheetCommentResolver {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        internal static Dictionary<string, ExcelCommentInspectionInfo> BuildLegacyCommentMap(object worksheetPart) {
            ArgumentNullException.ThrowIfNull(worksheetPart);
            ExcelPartRef worksheet = ExcelPartRef.FromSdk(worksheetPart);
            OfficeXmlNode comments = worksheet.FirstPartOfKind(ExcelPartKind.WorksheetComments).Root;
            OfficeXmlNode list = comments.Child(Spreadsheet, "commentList");
            var map = new Dictionary<string, ExcelCommentInspectionInfo>(StringComparer.OrdinalIgnoreCase);
            if (list.IsNone) return map;

            string[] authors = comments.Child(Spreadsheet, "authors").Children(Spreadsheet, "author").ToList()
                .Select(author => author.InnerText).ToArray();
            ExcelPartRef workbook = worksheet.PackageWorkbook;
            foreach (OfficeXmlNode comment in list.Children(Spreadsheet, "comment")) {
                string? reference = comment.Attribute("ref");
                if (string.IsNullOrWhiteSpace(reference)) continue;

                string? author = comment.UInt32Attribute("authorId") is uint authorId && authorId < authors.Length
                    ? authors[checked((int)authorId)] : null;
                OfficeXmlNode body = comment.Child(Spreadsheet, "text");
                string text = ExtractCommentText(body);
                map[reference!] = new ExcelCommentInspectionInfo {
                    Author = string.IsNullOrWhiteSpace(author) ? null : author,
                    Text = text,
                    RichTextRuns = ExtractCommentRuns(body, text, workbook),
                };
            }
            return map;
        }

        internal static Dictionary<string, string> BuildThreadedCommentPersonMap(object workbookPart) {
            ArgumentNullException.ThrowIfNull(workbookPart);
            return ExcelSheet.ReadThreadedPeople(ExcelPartRef.FromSdk(workbookPart));
        }

        internal static Dictionary<string, List<ExcelThreadedCommentInfo>> BuildThreadedCommentMap(
            object worksheetPart, IReadOnlyDictionary<string, string> people, string? sheetName = null) {
            ArgumentNullException.ThrowIfNull(worksheetPart);
            ArgumentNullException.ThrowIfNull(people);
            return ExcelSheet.ReadThreadedComments(ExcelPartRef.FromSdk(worksheetPart), people, sheetName ?? string.Empty)
                .GroupBy(comment => comment.CellReference, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.OrdinalIgnoreCase);
        }

        private static string ExtractCommentText(OfficeXmlNode body) {
            var text = new StringBuilder();
            foreach (OfficeXmlNode node in body.AllDescendants()) {
                if (node.Is(Spreadsheet, "t")) text.Append(node.InnerText);
                else if (IsLineBreak(node)) text.Append('\n');
            }
            return NormalizeMultilineText(text.ToString());
        }

        private static IReadOnlyList<ExcelRichTextRun> ExtractCommentRuns(OfficeXmlNode body, string expected, ExcelPartRef workbook) {
            var runs = new List<ExcelRichTextRun>();
            foreach (OfficeXmlNode node in body.Children()) {
                if (node.Is(Spreadsheet, "r")) {
                    OfficeXmlNode properties = node.Child(Spreadsheet, "rPr");
                    foreach (OfficeXmlNode child in node.Children()) AppendCommentRun(runs, child, properties, workbook);
                } else {
                    AppendCommentRun(runs, node, default, workbook);
                }
            }

            string extracted = NormalizeMultilineText(string.Concat(runs.Select(run => run.Text)));
            if (extracted != expected) return expected.Length == 0 ? Array.Empty<ExcelRichTextRun>() : new[] { new ExcelRichTextRun(expected) };
            return runs.Count == 0 ? Array.Empty<ExcelRichTextRun>() : runs.AsReadOnly();
        }

        private static void AppendCommentRun(List<ExcelRichTextRun> runs, OfficeXmlNode node, OfficeXmlNode properties, ExcelPartRef workbook) {
            string? text = node.Is(Spreadsheet, "t") ? node.InnerText : IsLineBreak(node) ? "\n" : null;
            if (text == null) return;
            OfficeXmlNode color = properties.Child(Spreadsheet, "color");
            OfficeXmlNode palette = color.HasAttribute("indexed")
                ? workbook.WorkbookStyles.Root.Child(Spreadsheet, "colors").Child(Spreadsheet, "indexedColors") : default;
            string? resolved = ExcelThemeColorResolver.Resolve(color, () => ExcelThemeColorResolver.FindColorScheme(workbook.Theme.Root), palette);
            runs.Add(ExcelRichTextRun.FromMarkup(text, properties, resolved));
        }

        private static bool IsLineBreak(OfficeXmlNode element) =>
            string.Equals(element.LocalName, "br", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(element.LocalName, "brk", StringComparison.OrdinalIgnoreCase);

        private static string NormalizeMultilineText(string value) {
            return value
                .Replace("\r\n", "\n")
                .Replace('\r', '\n');
        }
    }
}
