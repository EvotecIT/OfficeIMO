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
        Func<ExcelCommentInfo, bool> isBehindThread = NotesBehind(messages);
        var displayed = new List<ExcelCommentInfo>(notes.Count);
        foreach (ExcelCommentInfo note in notes) {
            if (!threads.TryGetValue(note.CellReference, out ExcelCommentInfo? thread)) displayed.Add(note);
            else if (threads.Remove(note.CellReference)) displayed.Add(isBehindThread(note) ? thread
                : new ExcelCommentInfo(note.CellReference, note.Row, note.Column, note.Author,
                    note.Text + "\n" + (string.IsNullOrWhiteSpace(thread.Author) ? string.Empty : thread.Author + ": ") + thread.Text));
        }
        displayed.AddRange(threads.Values);
        return displayed;
    }

    private static bool IsThreadPlaceholder(ExcelCommentInfo note) => string.IsNullOrWhiteSpace(note.Text)
        || note.Author?.StartsWith(ThreadNoteAuthorPrefix, StringComparison.OrdinalIgnoreCase) == true
        || note.Text.StartsWith("[Threaded comment]", StringComparison.OrdinalIgnoreCase)
            && note.Text.IndexOf(ThreadNoteLink, StringComparison.OrdinalIgnoreCase) >= 0;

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
            if (element.LocalName == "grpSp") {
                AddShapeTexts(ExcelDrawingMarkup.Children(element), drawings, cell, texts);
                continue;
            }
            string text = ReadDrawingText(element, drawings);
            string holder = element.LocalName == "graphicFrame" ? "nvGraphicFramePr" : "nvSpPr";
            if (text.Length > 0) texts.Add((cell, element.Child(Xdr, holder).Child(Xdr, "cNvPr").Attribute("name") ?? string.Empty, text));
        }
    }

    private static string ReadDrawingText(OfficeXmlNode element, ExcelPartRef drawings) {
        if (element.LocalName == "sp") return ReadParagraphs(element.Child(Xdr, "txBody"));
        if (element.LocalName != "graphicFrame") return string.Empty;
        OfficeXmlNode diagram = ExcelDrawingMarkup.Descendants(element).FirstOrDefault(node => node.Is(OfficeXmlNamespaces.Diagram, "relIds"));
        return diagram.Exists ? ReadParagraphs(drawings.GetPartById(diagram.Attribute(OfficeXmlNamespaces.Relationships, "dm")).Root) : string.Empty;
    }

    /// <summary>
    /// The texts of <see cref="GetShapeTexts"/> with their empty paragraphs, the place and look of the shape that shows
    /// each, and the formatting of its first characters.
    /// </summary>
    internal IReadOnlyList<(ExcelWorksheetDrawingObjectInfo Shape, string Text, ExcelRichTextRun Format)> GetPlacedShapeTexts() {
        // Placing a drawing measures the rows and columns before it, so a sheet without such text skips that.
        if (GetShapeTexts().Count == 0) return Array.Empty<(ExcelWorksheetDrawingObjectInfo, string, ExcelRichTextRun)>();
        ExcelPartRef worksheet = ExcelPartRef.Worksheet(this), drawings = worksheet.Drawings;
        ExcelPartRef workbook = worksheet.ParentParts().FirstOrDefault(static parent => parent.Kind == ExcelPartKind.Workbook);
        var texts = new List<(ExcelWorksheetDrawingObjectInfo Shape, string Text, ExcelRichTextRun Format)>();
        foreach (ExcelWorksheetDrawingObjectInfo shape in ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(this, drawsCharts: false)) {
            string text;
            var format = new ExcelRichTextRun(string.Empty);
            if (shape.Source.LocalName == "grpSp") {
                // A group that cannot be measured is listed as one drawing.
                var members = new List<(string? Cell, string Name, string Text)>();
                AddShapeTexts(ExcelDrawingMarkup.Children(shape.Source), drawings, null, members);
                text = string.Join("\n", members.Select(static member => member.Text));
            } else if (shape.Source.LocalName == "sp") {
                OfficeXmlNode body = shape.Source.Child(Xdr, "txBody");
                text = string.Join("\n", body.Children(OfficeXmlNamespaces.DrawingML, "p").ToList().Select(static paragraph => ExcelDrawingShapeReader.GetParagraphText(paragraph, "\n")));
                format = ExcelDrawingShapeReader.ReadFirstRunFormat(body, workbook) ?? format;
                if (shape.UnsupportedReason != null) ExcelWorksheetDrawingObjectResolver.ReadAppearance(shape, workbook, drawings);
            } else {
                text = ReadDrawingText(shape.Source, drawings);
            }
            if (!string.IsNullOrWhiteSpace(text)) texts.Add((shape, text, format));
        }
        return texts;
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
        foreach ((char field, string literal) in ReadHeaderFooterParts(section)) {
            text.Append(field switch {
                'P' => "&[Page]" + literal, 'N' => "&[Pages]", 'D' => "&[Date]", 'T' => "&[Time]",
                'A' => "&[Tab]", 'F' => "&[File]", 'Z' => "&[Path]", _ => literal
            });
            hasWords |= field == '\0' && literal.Any(char.IsLetterOrDigit);
        }
        return hasWords ? text.ToString().Trim() : string.Empty;
    }

    /// <summary>
    /// Splits a header or footer section into its literal text and its fields, named by their Excel code in upper case
    /// (<c>P</c>, <c>N</c>, <c>D</c>, <c>T</c>, <c>A</c>, <c>F</c>, <c>Z</c>). Codes for formatting and pictures are left out.
    /// The text of a page number is the signed number that Excel adds to it, as in <c>&amp;P+1</c>.
    /// </summary>
    internal static IReadOnlyList<(char Field, string Text)> ReadHeaderFooterParts(string section) {
        var parts = new List<(char Field, string Text)>();
        var text = new StringBuilder(section.Length);
        void EndText() {
            if (text.Length > 0) parts.Add(('\0', text.ToString()));
            text.Clear();
        }
        for (int index = 0; index < section.Length; index++) {
            char current = section[index];
            if (current != '&' || index + 1 >= section.Length) {
                text.Append(current);
                continue;
            }
            char code = section[++index];
            if (char.ToUpperInvariant(code) is 'P' or 'N' or 'D' or 'T' or 'A' or 'F' or 'Z') {
                EndText();
                parts.Add((char.ToUpperInvariant(code), code is 'P' or 'p' ? ReadPageAdjustment(section, ref index) : string.Empty));
            } else if (code == '[' && section.IndexOf(']', index) is var close and > 0 &&
                section.Substring(index + 1, close - index - 1).ToUpperInvariant() is
                    "PAGE" or "PAGES" or "DATE" or "TIME" or "TAB" or "FILE" or "PATH" or "PICTURE") {
                // The names that Excel's header box shows are accepted as well as its codes.
                string name = section.Substring(index + 1, close - index - 1).ToUpperInvariant();
                index = close;
                if (name == "PICTURE") continue;
                EndText();
                parts.Add((name switch { "PAGES" => 'N', "TAB" => 'A', "PATH" => 'Z', _ => name[0] }, name == "PAGE" ? ReadPageAdjustment(section, ref index) : string.Empty));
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
        EndText();
        return parts;
    }

    private static string ReadPageAdjustment(string section, ref int index) {
        int end = index + 1;
        if (end >= section.Length || section[end] is not ('+' or '-')) return string.Empty;
        end++;
        while (end < section.Length && section[end] is >= '0' and <= '9') end++;
        // A sign without a number, or a number that no page reaches, is ordinary text.
        if (end - index is < 3 or > 8) return string.Empty;
        string adjustment = section.Substring(index + 1, end - index - 1);
        index = end - 1;
        return adjustment;
    }

    /// <summary>Counts the conditional number formats that show words of their own.</summary>
    internal int CountConditionalFormatsWithWords() => GetConditionalFormattingRules().Count(static rule =>
        rule.DifferentialNumberFormat is { } format
        && OfficeIMO.Spreadsheet.SpreadsheetNumberFormatSyntax.Parse(format.Code).Tokens.Any(static token =>
            token.Kind == OfficeIMO.Spreadsheet.SpreadsheetNumberFormatTokenKind.Literal && token.Value.Any(char.IsLetter)));
}
