using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        /// <summary>Numbers a section's lines with Word's start, interval, distance, restart and "line number" style.</summary>
        private static void ConfigureNativeLineNumbers(PdfCore.PdfPageBuilder page, WordSection section, NativeDocumentDefaults defaults, NativeFontMap fontMap) {
            if (!NumbersNativeLines(section)) return;
            WordLineNumbering numbering = section.LineNumbering;
            WordParagraph source = section._document.CreateDetachedParagraphView();
            string? styleId = section._document.StylesNode().Elements().FirstOrDefault(style => style.IsW("style") &&
                style.WAttr("type") == "character" && string.Equals(style.WChild("name").WVal(), "line number", StringComparison.OrdinalIgnoreCase)).WAttr("styleId");
            if (styleId != null) {
                OfficeXmlNode paragraph = source.Node();
                OfficeXmlNode mark = paragraph.Append(paragraph.CreateElement(WordXml.W, "pPr")).Append(paragraph.CreateElement(WordXml.W, "rPr"));
                mark.Append(mark.CreateElement(WordXml.W, "rStyle")).SetAttribute(WordXml.W, "val", styleId);
            }
            WordParagraph run = source.ParagraphMarkRunView();
            page.NumberLines(new PdfCore.PdfLineNumbering {
                Start = numbering.Start,
                CountBy = numbering.CountBy,
                // Word's automatic distance is a quarter inch, and about half of that between columns.
                Distance = numbering.Distance is { } distance && distance.ToPoints() > 0D ? distance.ToPoints() : HasNativeTextColumns(section) ? 9D : 18D,
                Restart = numbering.Restart switch {
                    WordLineNumberRestart.NewSection => PdfCore.PdfLineNumberRestart.Section,
                    WordLineNumberRestart.Continuous => PdfCore.PdfLineNumberRestart.Never,
                    _ => PdfCore.PdfLineNumberRestart.Page
                },
                CreateRun = text => CreateNativeCellTextRun(text, run, nativeDefaults: defaults, nativeFontMap: fontMap)
            });
        }

        private static bool NumbersNativeLines(WordSection section) =>
            WordXml.ParseInt32(section.Node().WChild("lnNumType").WAttr("countBy")) is > 0;

        private static bool HasNativeTextColumns(WordSection section) =>
            WordXml.ParseInt32(section.Node().WChild("cols").WAttr("num")) is > 1;

        /// <summary>Whether a continuous section carries on the line numbers of the one before it.</summary>
        private static bool ContinuesNativeLineNumbers(WordSection previous, WordSection current) {
            if (!NumbersNativeLines(previous) && !NumbersNativeLines(current)) return true;
            WordLineNumbering first = previous.LineNumbering, second = current.LineNumbering;
            return NumbersNativeLines(previous) && NumbersNativeLines(current) && second.Restart != WordLineNumberRestart.NewSection &&
                first.Restart == second.Restart && first.Start == second.Start && first.CountBy == second.CountBy &&
                Equals(first.Distance, second.Distance) && HasNativeTextColumns(previous) == HasNativeTextColumns(current);
        }
    }
}
