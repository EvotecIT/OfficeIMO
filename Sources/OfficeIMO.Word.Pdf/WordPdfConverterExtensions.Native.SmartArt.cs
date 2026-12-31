using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>Projects each visible diagram that is not placed with the shape groups once, leaving its placement and width constraint to native PDF flow.</summary>
    private static List<OfficeDrawing> PrepareNativeRunSmartArt(WordParagraph paragraph,
        IReadOnlyList<WordParagraph> runs, WordPdfExportOptions? options, string source, ref int imageCount,
        bool isHeaderFooter = false, bool reportDiagnostics = true, NativeFontMap? fontMap = null) {
        var drawings = new List<OfficeDrawing>();
        var seen = new HashSet<OfficeXmlNode>();
        foreach (WordParagraph run in runs) {
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            // A source run may contain several diagrams or a picture before a diagram.
            // Content views let the semantic SmartArt accessor resolve every selected drawing.
            foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
                options?.CancellationToken.ThrowIfCancellationRequested();
                WordParagraph view = CreateNativeRunContentView(run, new[] { child });
                if (view.SmartArt is not WordSmartArt smartArt || !seen.Add(smartArt.DrawingNode())) continue;
                if (!isHeaderFooter && IsNativePlacedSmartArt(paragraph, child, options) &&
                    ReadNativeSmartArtGroup(run, child, options, out _, out bool simplified) is { Exists: true } group) {
                    if (reportDiagnostics && !IsNativeHiddenShapeGroupDrawing(child)) WarnNativeStoredSmartArt(options, source, group, simplified);
                    continue;
                }
                if (CreateNativeSmartArtDrawing(run, child, options, source, isHeaderFooter, reportDiagnostics, ref imageCount, fontMap) is { } drawing) drawings.Add(drawing);
            }
        }
        return drawings;
    }

    /// <summary>Whether every diagram of a run stands in the text of a table cell, which draws it there and reports what it leaves out.</summary>
    private static bool IsNativeCellSmartArt(WordParagraph paragraph, WordParagraph run) =>
        paragraph.Node().Ancestor(W, "tc").Exists && paragraph.Node().Ancestor(W, "txbxContent").IsNone && paragraph._document.EquationOccurrences(paragraph.Node()).Count == 0 &&
        run.EffectiveRunContentNodes().Where(IsNativeSmartArtDrawing).All(drawing => drawing.Child(Wp, "inline").Exists);

    /// <summary>Records running-content diagram coverage before its deferred drawing callbacks execute.</summary>
    private static void RecordNativeHeaderFooterSmartArtDiagnostics(WordParagraph paragraph, WordPdfExportOptions options, string source) {
        List<WordParagraph> runs = GetNativeRuns(paragraph);
        if (paragraph.Node().Ancestor(W, "tc").Exists || paragraph.Node().Ancestor(W, "txbxContent").Exists) {
            if (runs.Any(run => run.IsSmartArt && !IsNativeHiddenTextRun(run, paragraph)))
                AddNativeExportWarning(options, "native-header-footer-smart-art-unsupported", source,
                    "SmartArt nested in a header/footer table cell or text box is not mapped by the shared diagram flow.");
            return;
        }
        int imageCount = 0;
        PrepareNativeRunSmartArt(paragraph, runs, options, source, ref imageCount, isHeaderFooter: true);
    }

    /// <summary>Enters semantic diagram scenes into the same measured flow as other body and running-content objects.</summary>
    private static bool RenderNativeSmartArt(INativePdfFlow pdf, IReadOnlyList<OfficeDrawing> drawings,
        global::OfficeIMO.OfficeAlignment align, NativeObjectParagraphSpacing? paragraphSpacing = null) {
        foreach (OfficeDrawing drawing in drawings) {
            RenderNativeFlowObject(pdf, paragraphSpacing, flow => flow.Drawing(drawing, align,
                spacingBefore: 0D, spacingAfter: 0D,
                style: new PdfCore.PdfDrawingStyle { ConstrainToContentWidth = true, ConstrainToContentHeight = true }), alignToLineTop: true);
        }
        return drawings.Count > 0;
    }
}
