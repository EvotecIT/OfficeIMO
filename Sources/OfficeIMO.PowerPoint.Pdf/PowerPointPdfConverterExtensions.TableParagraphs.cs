using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    // Keep paragraph boundaries in the PDF owner's existing paragraph model;
    // flattening them to newlines discards leading, blank marks and spacing.
    private static IReadOnlyList<PdfCore.PdfTableCellParagraph> CreatePdfTableCellParagraphs(
        PptCore.PowerPointTableCell cell, string? fallbackFontFamily, double fallbackFontSize,
        double fallbackLineHeight, int slideNumber, PowerPointPdfExportOptions options,
        IReadOnlyList<OfficeXmlNode> tableDefaults) {
        var paragraphs = new List<PdfCore.PdfTableCellParagraph>();
        var numbering = new PptCore.PowerPointParagraphNumberingState();
        bool reportedListLayout = false;
        foreach (OfficeXmlNode paragraph in cell.Element.Child(DrawingNamespace, "txBody").Children(DrawingNamespace, "p")) {
            options.CancellationToken.ThrowIfCancellationRequested();
            var wrapped = new PptCore.PowerPointParagraph(paragraph, cell.SlidePartRef, cell.OwnerPartRef);
            IReadOnlyList<OfficeXmlNode> sources = ResolveTableParagraphTextPropertySources(cell, paragraph, tableDefaults);
            double fontSize = ReadRunFontSize(sources) ?? fallbackFontSize;
            var runs = new List<PdfCore.PdfTextRun>();
            if (numbering.CreateMarker(wrapped) is string marker) {
                runs.Add(CreatePdfTableCellListMarker(cell, wrapped, marker,
                    fallbackFontFamily, fontSize, slideNumber, options, tableDefaults));
                if (!reportedListLayout) {
                    AddWarning(options, slideNumber, "table-list-layout-approximation",
                        "PowerPoint table list markers and counters are retained as inline text. Marker positioning is approximated.");
                    reportedListLayout = true;
                }
            }
            AppendPdfTableCellParagraphRuns(runs, paragraph, cell, fallbackFontFamily, fallbackFontSize, slideNumber, options, tableDefaults);
            if (runs.Count == 0 || runs.All(run => string.IsNullOrEmpty(run.Text))) {
                string? family = ReadRunFontName(cell, sources) ?? fallbackFontFamily;
                runs.Clear();
                runs.Add(new PdfCore.PdfTextRun(string.Empty, fontSize: global::OfficeIMO.OfficeLength.Points(fontSize), standardFont: MapFont(family), fontFamily: family));
            }
            PdfCore.PdfLineSpacing lineSpacing = wrapped.ExactLineSpacing?.ToPoints() is double points
                ? PdfCore.PdfLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(Math.Max(1D, points)))
                : PdfCore.PdfLineSpacing.Multiple(Math.Max(.01D, wrapped.LineSpacingMultiple * PptCore.PowerPointEffectiveParagraphStyle.SingleLineFactor ?? fallbackLineHeight));
            paragraphs.Add(new PdfCore.PdfTableCellParagraph(runs,
                spacingBefore: global::OfficeIMO.OfficeLength.Points(Math.Max(0D, wrapped.SpacingBefore?.ToPoints() ?? 0D)),
                spacingAfter: global::OfficeIMO.OfficeLength.Points(Math.Max(0D, wrapped.SpacingAfter?.ToPoints() ?? 0D)),
                alignment: MapAlign(wrapped.Alignment ?? cell.HorizontalAlignment),
                leftIndent: global::OfficeIMO.OfficeLength.Points(wrapped.IndentStart?.ToPoints() ?? 0D),
                firstLineIndent: global::OfficeIMO.OfficeLength.Points(wrapped.FirstLineIndent?.ToPoints() ?? 0D),
                fontSize: global::OfficeIMO.OfficeLength.Points(fontSize), lineSpacing: lineSpacing));
        }
        return paragraphs;
    }

    private static IReadOnlyList<OfficeXmlNode> ResolveTableParagraphTextPropertySources(
        PptCore.PowerPointTableCell cell, OfficeXmlNode paragraph, IReadOnlyList<OfficeXmlNode> tableDefaults) {
        bool blank = !paragraph.ContentDescendants(DrawingNamespace, "t").Any(text => text.InnerText.Length != 0);
        OfficeXmlNode first = default;
        foreach (OfficeXmlNode child in paragraph.Children()) {
            if (child.NamespaceId != DrawingNamespace || child.LocalName is not ("r" or "fld")) continue;
            first = child.Child(DrawingNamespace, "rPr");
            if (first.Exists) break;
        }
        OfficeXmlNode mark = blank ? paragraph.Child(DrawingNamespace, "endParaRPr") : default;
        var sources = ResolveTableTextPropertySources(cell, paragraph, mark.Exists ? mark : first, tableDefaults).ToList();
        if (mark.Exists && first.Exists) sources.Insert(1, first);
        return sources;
    }
}
