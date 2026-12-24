using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>
/// The page, styles and tables the Word templates share. Text in square brackets becomes a merge field, so
/// <c>"Invoice [InvoiceNumber]"</c> is the word and the field. Formatting comes from paragraph styles, which also apply
/// to the merged values and can be changed in Word for the whole document.
/// </summary>
internal sealed class WordTemplateLayout : IDisposable {
    private static readonly OfficeColor Accent = OfficeColor.Parse("1F4E5F"), Soft = OfficeColor.Parse("E8F0F2"),
        Line = OfficeColor.Parse("B9C9CE"), Muted = OfficeColor.Parse("55656D");

    internal WordTemplateLayout(string path, string title, string footer) {
        Document = WordDocument.Create(path, new WordCreateOptions { Theme = OfficeTheme.Modern });
        Document.PageSetup.Size.PaperSize = WordPaperSize.A4;
        Document.Properties.Title = title;

        Style("Name", 17, Accent, bold: true, after: 2);
        Style("Kind", 26, Accent, bold: true, after: 2).Alignment = OfficeAlignment.Right;
        Style("Headline", 24, Accent, bold: true, after: 6);
        Style("Role", 11, null, bold: true, after: 2);
        Style("Label", 8.5, Muted, bold: true, before: 2, after: 1);
        Style("Detail", 10, null, after: 2);
        Style("Quiet", 9, Muted, after: 2);
        Style("Section", 13, Accent, bold: true, before: 16, after: 5).KeepWithNext = true;
        Document.Styles["Section"].OutlineLevel = 0;
        Style("Text", 10.5, null, after: 7);
        Style("Column", 9, OfficeColor.White, bold: true, before: 4, after: 4);
        Style("Entry", 10, null, before: 4, after: 4);
        Style("Total", 11.5, Accent, bold: true, before: 5, after: 5);

        WordParagraph page = Document.PageSetup.Footer.AddParagraph();
        page.StyleId("Quiet");
        page.AddTabStop(OfficeLength.Centimeters(16), WordTabAlignment.Right);
        Fill(page, footer + "\tPage ");
        AddField(page, WordFieldType.Page, "1");
        page.AddText(" of ");
        AddField(page, WordFieldType.NumPages, "1");
    }

    internal WordDocument Document { get; }

    internal void Add(string style, string text) => Write(Document.AddParagraph(), style, text);

    /// <summary>A table without lines that places blocks side by side. Each line starts with its style: <c>"Name|[Company]"</c>.</summary>
    internal void Columns(int[] widths, params string[][] cells) {
        WordTable table = Table(1, widths);
        table.Rows[0].Cells[0].PaddingLeft = OfficeLength.Points(0);
        for (int column = 0; column < cells.Length; column++) Lines(table.Rows[0].Cells[column], cells[column]);
        Gap();
    }

    /// <summary>The same as <see cref="Columns"/> on a tinted panel, for the facts a reader looks up first.</summary>
    internal void Panel(int[] widths, params string[][] cells) {
        WordTable table = Table(1, widths);
        for (int column = 0; column < cells.Length; column++) {
            WordTableCell cell = table.Rows[0].Cells[column];
            cell.FillColor = Soft;
            cell.PaddingTop = cell.PaddingBottom = OfficeLength.Points(7);
            cell.PaddingLeft = cell.PaddingRight = OfficeLength.Points(9);
            Lines(cell, cells[column]);
        }
        Gap();
    }

    /// <summary>A heading row and one row of merge fields to repeat for each record. Columns from <paramref name="right"/> on align right.</summary>
    internal void Rows(int[] widths, string[] headings, string[] fields, int right = int.MaxValue) {
        WordTable table = Table(2, widths);
        table.RepeatHeaderRow = true;
        for (int column = 0; column < widths.Length; column++) {
            WordTableCell heading = table.Rows[0].Cells[column], field = table.Rows[1].Cells[column];
            heading.FillColor = Accent;
            Write(heading.Paragraphs[0], "Column", headings[column]);
            Write(field.Paragraphs[0], "Entry", fields[column]);
            if (column >= right) heading.Paragraphs[0].Alignment = field.Paragraphs[0].Alignment = OfficeAlignment.Right;
            Underline(field);
        }
        Gap();
    }

    /// <summary>One row without a heading to repeat for each record, such as a job in a CV.</summary>
    internal void Entries(int[] widths, params string[][] cells) {
        WordTable table = Table(1, widths);
        table.Rows[0].AllowRowBreakAcrossPages = false;
        for (int column = 0; column < cells.Length; column++) {
            WordTableCell cell = table.Rows[0].Cells[column];
            cell.PaddingTop = cell.PaddingBottom = OfficeLength.Points(5);
            Lines(cell, cells[column]);
            Underline(cell);
        }
        Gap();
    }

    /// <summary>Amounts under a table of rows, the last one emphasized.</summary>
    internal void Totals(int[] widths, params string[][] rows) {
        WordTable table = Table(rows.Length, widths);
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 1; column < 3; column++) {
                WordTableCell cell = table.Rows[row].Cells[column];
                bool last = row == rows.Length - 1;
                Write(cell.Paragraphs[0], last ? "Total" : "Entry", rows[row][column - 1]);
                if (column == 2) cell.Paragraphs[0].Alignment = OfficeAlignment.Right;
                if (last) cell.FillColor = Soft; else Underline(cell);
            }
        }
        Gap();
    }

    /// <summary>Lines to sign on, with what belongs on each underneath.</summary>
    internal void Signatures(params string[] captions) {
        WordTable table = Table(2, [55, 10, 35]);
        table.Rows[0].Height = OfficeLength.Points(34);
        for (int index = 0; index < captions.Length; index++) {
            Underline(table.Rows[0].Cells[index * 2]);
            Write(table.Rows[1].Cells[index * 2].Paragraphs[0], "Quiet", captions[index]);
        }
        Gap();
    }

    public void Dispose() => Document.Dispose();

    private WordTable Table(int rows, int[] widths) {
        WordTable table = Document.AddTable(rows, widths.Length, WordTableStyle.TableNormal);
        table.WidthPercentage(100);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.ColumnWidths = widths.Select(width => (WordTableWidth?)WordTableWidth.Percent(width)).ToList();
        return table;
    }

    // Word joins tables that follow each other, so a small paragraph keeps them apart.
    private void Gap() {
        WordParagraph gap = Document.AddParagraph();
        gap.StyleId("Quiet");
    }

    private static void Underline(WordTableCell cell) {
        cell.Borders.BottomStyle = WordBorderStyle.Single;
        cell.Borders.BottomSize = OfficeLength.Points(0.5);
        cell.Borders.BottomColor = Line;
    }

    private static void Lines(WordTableCell cell, string[] lines) {
        for (int index = 0; index < lines.Length; index++) {
            string[] parts = lines[index].Split('|', 2);
            Write(index == 0 ? cell.Paragraphs[0] : cell.AddParagraph(), parts[0], parts[1]);
        }
    }

    private static void Write(WordParagraph paragraph, string style, string text) {
        paragraph.StyleId(style);
        Fill(paragraph, text);
    }

    private static void Fill(WordParagraph paragraph, string text) {
        for (int position = 0; position < text.Length;) {
            int open = text.IndexOf('[', position), close = open < 0 ? -1 : text.IndexOf(']', open);
            if (close < 0) { paragraph.AddText(text[position..]); return; }
            if (open > position) paragraph.AddText(text[position..open]);
            string name = text[(open + 1)..close];
            // Shows the field by its name, as Word does, so the blank template says what belongs where.
            AddField(paragraph, WordFieldType.MergeField, "«" + name + "»", "\"" + name + "\"");
            position = close + 1;
        }
    }

    private static void AddField(WordParagraph paragraph, WordFieldType type, string text, params string[] parameters) {
        WordField field = paragraph.AddField(type, parameters: [.. parameters]);
        field.Text = text;
        // Word asks whether to update fields each time it opens a file with a field marked for update.
        field.UpdateField = false;
    }

    private WordStyle Style(string id, double size, OfficeColor? color, bool bold = false, double before = 0, double after = 0) {
        WordStyle style = Document.Styles.AddParagraphStyle(id, "Template " + id.ToLowerInvariant());
        style.BasedOnStyleId = "Normal";
        style.FontSize = OfficeLength.Points(size);
        if (color is { } value) style.Color = value;
        if (bold) style.Bold = true;
        style.SpacingBefore = OfficeLength.Points(before);
        style.SpacingAfter = OfficeLength.Points(after);
        return style;
    }
}
