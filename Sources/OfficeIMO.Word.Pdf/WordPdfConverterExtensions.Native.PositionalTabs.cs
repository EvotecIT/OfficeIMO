using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private static PdfCore.PdfTextRun CreateNativePositionalTab(OfficeXmlNode tab, WordParagraph run, WordParagraph paragraph,
        NativeDocumentDefaults defaults, NativeFontMap? fontMap, NativeTableStyleDefaults? tableDefaults = null) {
        string? alignment = tab.WAttr("alignment");
        double fraction = alignment == "center" ? 0.5D : alignment == "right" ? 1D : 0D;
        PdfCore.PdfTabAlignment pdfAlignment = alignment == "center" ? PdfCore.PdfTabAlignment.Center :
            alignment == "right" ? PdfCore.PdfTabAlignment.Right : PdfCore.PdfTabAlignment.Left;
        PdfCore.PdfTabLeaderStyle leader = tab.WAttr("leader") switch {
            "dot" => PdfCore.PdfTabLeaderStyle.Dots,
            "hyphen" => PdfCore.PdfTabLeaderStyle.Hyphens,
            "underscore" => PdfCore.PdfTabLeaderStyle.Underscores,
            _ => PdfCore.PdfTabLeaderStyle.None
        };
        double left, right;
        if (tableDefaults != null) {
            var indentation = ResolveNativeTableCellParagraphIndentation(paragraph, tableDefaults,
                WordDocumentTraversal.GetListInfo(paragraph)?.MarkerVisible == true);
            left = indentation.Left;
            right = indentation.Right;
        } else {
            PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(paragraph, defaults);
            if (WordDocumentTraversal.GetListInfo(paragraph)?.MarkerVisible == true) ApplyNativeInlineListIndent(paragraph, style);
            left = style.IndentStart.ToPoints();
            right = style.IndentEnd.ToPoints();
        }
        // Native controls distinguish center tabs from a symmetric midpoint of
        // the indented frame: an indent-relative center follows the leading
        // indent but ignores the trailing indent. Right tabs still stop at it.
        double offset = tab.WAttr("relativeTo") == "indent"
            ? alignment == "center" ? right / 2D : 0D
            : fraction * (left + right) - left;
        return PdfCore.PdfTextRun.RelativeTab(pdfAlignment, leader, fraction, offset,
            CreateNativeCellTextRun(string.Empty, run, tableDefaults, defaults, fontMap));
    }

    private static bool HasNativePositionalTabs(WordParagraph run) =>
        run.EffectiveRunContentNodes().Any(child => child.IsW("ptab"));
}
