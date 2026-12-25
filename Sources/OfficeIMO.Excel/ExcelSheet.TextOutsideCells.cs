using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

/// <summary>Words a worksheet shows outside its cells, for the exporters that write text.</summary>
public partial class ExcelSheet {
    /// <summary>
    /// The notes as Excel shows them, with each comment thread as one note: its first author and text, then the
    /// replies. Excel also saves a note for older versions beside every thread, which only tells the reader to upgrade;
    /// its author is the thread's id. Any other note in the same cell comes before the thread.
    /// </summary>
    internal IReadOnlyList<ExcelCommentInfo> GetDisplayedComments() {
        IReadOnlyList<ExcelCommentInfo> notes = GetComments();
        IReadOnlyList<ExcelThreadedCommentInfo> messages = GetThreadedComments();
        if (messages.Count == 0) return notes;
        var threads = messages.GroupBy(message => message.CellReference, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, CreateThreadNote, StringComparer.OrdinalIgnoreCase);
        var displayed = new List<ExcelCommentInfo>(notes.Count);
        foreach (ExcelCommentInfo note in notes) {
            if (!threads.TryGetValue(note.CellReference, out ExcelCommentInfo? thread)) displayed.Add(note);
            else if (threads.Remove(note.CellReference)) displayed.Add(IsThreadPlaceholder(note) ? thread
                : new ExcelCommentInfo(note.CellReference, note.Row, note.Column, note.Author,
                    note.Text + "\n" + (string.IsNullOrWhiteSpace(thread.Author) ? string.Empty : thread.Author + ": ") + thread.Text));
        }
        displayed.AddRange(threads.Values);
        return displayed;
    }

    private static bool IsThreadPlaceholder(ExcelCommentInfo note) => string.IsNullOrWhiteSpace(note.Text)
        || note.Author?.StartsWith("tc=", StringComparison.OrdinalIgnoreCase) == true
        || note.Text.StartsWith("[Threaded comment]", StringComparison.OrdinalIgnoreCase);

    private static ExcelCommentInfo CreateThreadNote(IGrouping<string, ExcelThreadedCommentInfo> thread) {
        // A reply may be stored before the message it answers.
        List<ExcelThreadedCommentInfo> messages = thread.OrderBy(message => string.IsNullOrEmpty(message.ParentId) ? 0 : 1).ToList();
        var text = new StringBuilder(messages[0].Text);
        foreach (ExcelThreadedCommentInfo reply in messages.Skip(1)) {
            text.Append('\n');
            if (!string.IsNullOrWhiteSpace(reply.Author)) text.Append(reply.Author).Append(": ");
            text.Append(reply.Text);
        }
        (int row, int column) = ExcelA1.ParseCellRef(thread.Key);
        return new ExcelCommentInfo(thread.Key, row, column, messages[0].Author, text.ToString());
    }

    /// <summary>
    /// The text of the sheet's shapes, text boxes, groups and SmartArt in drawing order, with the cell each drawing
    /// starts in (null for one placed on the sheet itself). Hidden drawings are left out.
    /// </summary>
    internal IReadOnlyList<(string? Cell, string Name, string Text)> GetShapeTexts() {
        ExcelPartRef drawings = ExcelPartRef.Worksheet(this).Drawings;
        if (drawings.Root.IsNone) return Array.Empty<(string?, string, string)>();
        var texts = new List<(string? Cell, string Name, string Text)>();
        foreach (OfficeXmlNode anchor in ExcelDrawingMarkup.Children(drawings.Root)) {
            OfficeXmlNode from = anchor.Child(Xdr, "from");
            string? cell = int.TryParse(from.Child(Xdr, "row").InnerText, out int row) && int.TryParse(from.Child(Xdr, "col").InnerText, out int column)
                && row is >= 0 and < 1048576 && column is >= 0 and < 16384 ? ExcelA1.CellReference(row + 1, column + 1) : null;
            AddShapeTexts(ExcelDrawingMarkup.Children(anchor), drawings, cell, texts);
        }
        return texts;
    }

    private static void AddShapeTexts(IEnumerable<OfficeXmlNode> elements, ExcelPartRef drawings, string? cell,
        List<(string? Cell, string Name, string Text)> texts) {
        foreach (OfficeXmlNode element in elements) {
            if (element.NamespaceId != Xdr || ExcelWorksheetDrawingObjectResolver.IsHiddenDrawing(element)) continue;
            string text = string.Empty, holder = "nvSpPr";
            if (element.LocalName == "grpSp") {
                AddShapeTexts(ExcelDrawingMarkup.Children(element), drawings, cell, texts);
            } else if (element.LocalName == "sp") {
                text = ReadParagraphs(element.Child(Xdr, "txBody"));
            } else if (element.LocalName == "graphicFrame") {
                holder = "nvGraphicFramePr";
                OfficeXmlNode diagram = ExcelDrawingMarkup.Descendants(element).FirstOrDefault(node => node.Is(OfficeXmlNamespaces.Diagram, "relIds"));
                if (diagram.Exists) text = ReadParagraphs(drawings.GetPartById(diagram.Attribute(OfficeXmlNamespaces.Relationships, "dm")).Root);
            }
            if (text.Length > 0) texts.Add((cell, element.Child(Xdr, holder).Child(Xdr, "cNvPr").Attribute("name") ?? string.Empty, text));
        }
    }

    /// <summary>The non-empty paragraphs of any DrawingML text below a node, one per line.</summary>
    internal static string ReadParagraphs(OfficeXmlNode parent) {
        if (parent.IsNone) return string.Empty;
        return string.Join("\n", ExcelDrawingMarkup.Descendants(parent).Where(node => node.Is(OfficeXmlNamespaces.DrawingML, "p"))
            .Select(paragraph => ExcelDrawingShapeReader.GetParagraphText(paragraph, "\n")).Where(text => !string.IsNullOrWhiteSpace(text)));
    }

    /// <summary>
    /// The words of the page headers and footers, each distinct line once. Page numbers, dates and file names appear as
    /// Excel's header box shows them (<c>&amp;[Page]</c>); a line that holds nothing else is left out.
    /// </summary>
    internal IReadOnlyList<(bool Footer, string Text)> GetHeaderFooterTexts() {
        ExcelHeaderFooterInfo info = GetHeaderFooter();
        var lines = new List<(bool Footer, string Text)>();
        void Add(bool footer, params string[] sections) {
            foreach (string section in sections) {
                string text = ReadHeaderFooterText(section);
                if (text.Length > 0 && !lines.Contains((footer, text))) lines.Add((footer, text));
            }
        }
        if (info.DifferentFirstPage) Add(false, info.FirstHeaderLeft, info.FirstHeaderCenter, info.FirstHeaderRight);
        Add(false, info.HeaderLeft, info.HeaderCenter, info.HeaderRight);
        if (info.DifferentOddAndEvenPages) Add(false, info.EvenHeaderLeft, info.EvenHeaderCenter, info.EvenHeaderRight);
        if (info.DifferentFirstPage) Add(true, info.FirstFooterLeft, info.FirstFooterCenter, info.FirstFooterRight);
        Add(true, info.FooterLeft, info.FooterCenter, info.FooterRight);
        if (info.DifferentOddAndEvenPages) Add(true, info.EvenFooterLeft, info.EvenFooterCenter, info.EvenFooterRight);
        return lines;
    }

    private static string ReadHeaderFooterText(string section) {
        var text = new StringBuilder(section.Length);
        bool hasWords = false;
        for (int index = 0; index < section.Length; index++) {
            char current = section[index];
            if (current != '&' || index + 1 >= section.Length) {
                text.Append(current);
                hasWords |= char.IsLetterOrDigit(current);
                continue;
            }
            char code = section[++index];
            string? field = char.ToUpperInvariant(code) switch {
                'P' => "&[Page]", 'N' => "&[Pages]", 'D' => "&[Date]", 'T' => "&[Time]",
                'A' => "&[Tab]", 'F' => "&[File]", 'Z' => "&[Path]", _ => null
            };
            if (field != null) {
                text.Append(field);
            } else if (code == '&') {
                text.Append('&');
            } else if (code == '"') {
                int end = section.IndexOf('"', index + 1);
                index = end < 0 ? section.Length : end;
            } else if (code is 'K' or 'k') {
                // A color is six hexadecimal digits, or a theme color with a signed three-digit tint.
                index = Math.Min(section.Length - 1, index + 6);
            } else if (char.IsDigit(code)) {
                while (index + 1 < section.Length && char.IsDigit(section[index + 1])) index++;
            }
            // The other codes switch bold, underline and the like, or place a picture.
        }
        return hasWords ? text.ToString().Trim() : string.Empty;
    }

    /// <summary>Counts the conditional number formats that show words of their own.</summary>
    internal int CountConditionalFormatsWithWords() => GetConditionalFormattingRules().Count(static rule =>
        rule.DifferentialNumberFormat is { } format
        && OfficeIMO.Spreadsheet.SpreadsheetNumberFormatSyntax.Parse(format.Code).Tokens.Any(static token =>
            token.Kind == OfficeIMO.Spreadsheet.SpreadsheetNumberFormatTokenKind.Literal && token.Value.Any(char.IsLetter)));
}
